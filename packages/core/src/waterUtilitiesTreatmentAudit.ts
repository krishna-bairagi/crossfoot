import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

/**
 * Crossfoot v11.6.0 — Commercial Engine #94:
 * Institutional Water, Wastewater, Desalination & Environmental Water Utilities / Treatment Audit Engine.
 *
 * Covers global regulated water utilities, water-treatment OEMs/metering, and desalination concessions:
 *   - Regulated Water & Wastewater Utilities (American Water Works / AWK, Essential Utilities / WTRG,
 *     California Water Service / CWT, SJW Group, Middlesex Water, Severn Trent, United Utilities,
 *     Pennon Group, Sabesp)
 *   - Water Treatment Tech, Filtration & Smart Metering (Xylem, Pentair, Veralto, Badger Meter,
 *     Mueller Water Products, Kurita Water, Evoqua, Watts Water, Zurn Elkay)
 *   - Desalination & Municipal Concessions (Veolia, Suez, Acciona Agua, Consolidated Water,
 *     IDE Technologies, ACWA Power Water)
 *
 * 16 Institutional Mathematical Proofs + 5 Subsector-Tiered AMBER Watches:
 *   1. WATER_REV_MIX_PROOF               — Water Supply + Wastewater + Treatment/Metering = Total Revenue + Regulated/Water Mix %
 *   2. WATER_VOLUME_TARIFF_PROOF         — Billed Water Volume × Effective Tariff/Rate = Water Supply Revenue
 *   3. WATER_NRW_LOSS_PROOF              — System Input Volume − Billed Volume = Non-Revenue Water (NRW) + NRW % = NRW ÷ Input
 *   4. WATER_RATE_BASE_ROLLFORWARD_PROOF — Beg Rate Base (RCV/RAB) + CapEx + Acquisitions − D&A − Retirements/DTL = End Rate Base
 *   5. WATER_RATE_BASE_CARRYFORWARD_PROOF— Strict FY/Q/H consecutive Prior Ending Rate Base = Current Beginning Rate Base
 *   6. WATER_ALLOWED_ROE_PROOF           — Earned ROE % = Annualized Net Income ÷ Ending/Average Common Equity
 *   7. WATER_OM_EFFICIENCY_PROOF         — O&M Efficiency Ratio % = O&M Expense ÷ Total Revenue
 *   8. WATER_GROSS_MARGIN_PROOF          — Gross Profit (Rev − Cost of Water/Sales) + Gross Margin %
 *   9. WATER_EBITDA_BRIDGE_PROOF         — Adj. EBITDA = Operating Income + D&A + Adjustments + Adj. EBITDA Margin %
 *  10. WATER_CAPEX_INTENSITY_PROOF       — Growth + Maintenance/Renewal CapEx = Total CapEx + CapEx Intensity % = CapEx ÷ Rev
 *  11. WATER_FCF_CONV_PROOF              — Free Cash Flow (CFO − CapEx) + FCF Conversion % (FCF ÷ Adj. NI or Adj. EBITDA)
 *  12. WATER_FFO_DEBT_PROOF              — Moody's / S&P FFO / Total Debt % = Annualized FFO ÷ Total Debt
 *  13. WATER_NET_DEBT_PROOF              — Net Debt = Total Debt − Cash & Equivalents
 *  14. WATER_LEVERAGE_PROOF              — Net Debt / Annualized Adj. EBITDA (+ non-positive EBITDA guard)
 *  15. WATER_DOMAIN_PROOF                — Non-negative Revenue/Volume/Rate Base/CapEx/Debt/Cash & [0%, 100%] pct bounds
 *  16. WATER_EVAL_ERROR                  — Formula error (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!) halt
 *   + 5 Independent Subsector-Tiered AMBER Watches:
 *     - WATER_WATCH_NRW_LOSS             — Non-Revenue Water (NRW) Leakage > 20.0%
 *     - WATER_WATCH_ROE_SPREAD           — Earned ROE trailing Allowed ROE by > 50 bps (or < 8.0%)
 *     - WATER_WATCH_OM_EFFICIENCY        — O&M Efficiency Ratio > 38% (Regulated Utility) / > 72% (Treatment/Concessions)
 *     - WATER_WATCH_FFO_DEBT             — Moody's / S&P FFO / Total Debt < 12.0%
 *     - WATER_WATCH_LEVERAGE             — Net Debt / Adj. EBITDA > 6.0× (Regulated Utility) / > 3.5× (Tech/Concessions)
 */

export type WaterSubsector =
  | "REGULATED_WATER_UTILITIES"
  | "WATER_TREATMENT_TECH_METERING"
  | "DESALINATION_MUNICIPAL_CONCESSIONS"
  | "GENERAL_WATER_UTILITIES";

export type WaterAuditCheckKind =
  | "WATER_REV_MIX_PROOF"
  | "WATER_VOLUME_TARIFF_PROOF"
  | "WATER_NRW_LOSS_PROOF"
  | "WATER_RATE_BASE_ROLLFORWARD_PROOF"
  | "WATER_RATE_BASE_CARRYFORWARD_PROOF"
  | "WATER_ALLOWED_ROE_PROOF"
  | "WATER_OM_EFFICIENCY_PROOF"
  | "WATER_GROSS_MARGIN_PROOF"
  | "WATER_EBITDA_BRIDGE_PROOF"
  | "WATER_CAPEX_INTENSITY_PROOF"
  | "WATER_FCF_CONV_PROOF"
  | "WATER_FFO_DEBT_PROOF"
  | "WATER_NET_DEBT_PROOF"
  | "WATER_LEVERAGE_PROOF"
  | "WATER_DOMAIN_PROOF"
  | "WATER_EVAL_ERROR"
  | "WATER_WATCH_NRW_LOSS"
  | "WATER_WATCH_ROE_SPREAD"
  | "WATER_WATCH_OM_EFFICIENCY"
  | "WATER_WATCH_FFO_DEBT"
  | "WATER_WATCH_LEVERAGE";

export interface WaterAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface WaterAuditCheck {
  id: string;
  kind: WaterAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "VOLUME" | "RATE";
  refs: WaterAuditRef[];
}

export interface WaterPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: WaterSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  // Revenue Mix
  waterSupplyRevenue?: number;
  wastewaterRevenue?: number;
  treatmentServicesRevenue?: number;
  totalRevenue?: number;
  regulatedWaterMixPct?: number;
  // Volume, Tariff & Non-Revenue Water (NRW)
  systemInputVolume?: number; // canonical unit (gallons or m3)
  billedVolume?: number;
  nrwVolume?: number;
  nrwPct?: number;
  effectiveTariff?: number; // currency per canonical volume unit (normalized to per-gallon / per-m3)
  // Regulated Rate Base (RCV / RAB) Rollforward
  begRateBase?: number;
  rateBaseCapex?: number;
  rateBaseAcquisitions?: number;
  rateBaseDepr?: number;
  rateBaseOtherAdj?: number;
  endRateBase?: number;
  // ROE & Equity
  netIncome?: number;
  commonEquity?: number;
  earnedRoePct?: number;
  allowedRoePct?: number;
  // O&M, Margins & Adj. EBITDA
  omExpense?: number;
  omEfficiencyPct?: number;
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  depreciationAmort?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  // CapEx, Cash Flow, FFO/Debt & Leverage
  growthCapex?: number;
  maintenanceCapex?: number;
  totalCapex?: number;
  capexIntensityPct?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  ffo?: number;
  ffoToDebtPct?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface WaterAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: WaterSubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestRegulatedWaterMixPct?: number;
  latestBilledVolume?: number;
  latestNrwPct?: number;
  latestEndRateBase?: number;
  latestEarnedRoePct?: number;
  latestAllowedRoePct?: number;
  latestOmEfficiencyPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestCapexIntensityPct?: number;
  latestFreeCashFlow?: number;
  latestFfoToDebtPct?: number;
  latestNetDebtToEbitda?: number;
}

export interface WaterAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: WaterAuditMetrics;
  schedule: WaterPeriodSchedule[];
  checks: WaterAuditCheck[];
  warnings: string[];
}

export interface WaterAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface WaterAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "WATER_REV"
  | "WASTEWATER_REV"
  | "TREATMENT_REV"
  | "TOTAL_REV"
  | "REG_MIX_PCT"
  | "SYS_INPUT_VOL"
  | "BILLED_VOL"
  | "NRW_VOL"
  | "NRW_PCT"
  | "TARIFF_RATE"
  | "BEG_RATE_BASE"
  | "RB_CAPEX"
  | "RB_ACQ"
  | "RB_DEPR"
  | "RB_OTHER_ADJ"
  | "END_RATE_BASE"
  | "NET_INCOME"
  | "COMMON_EQUITY"
  | "EARNED_ROE_PCT"
  | "ALLOWED_ROE_PCT"
  | "OM_EXPENSE"
  | "OM_EFF_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "OP_INCOME"
  | "OP_MARGIN_PCT"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "GROWTH_CAPEX"
  | "MAINT_CAPEX"
  | "TOTAL_CAPEX"
  | "CAPEX_INTENSITY_PCT"
  | "CFO"
  | "FCF"
  | "FCF_CONV_PCT"
  | "FFO"
  | "FFO_DEBT_PCT"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  inlineVolFamily?: "GAL" | "M3" | "CCF";
  ccy?: string;
  rowScaleOverride?: number;
  volFamily?: "GAL" | "M3" | "CCF";
  tariffDivisor?: number; // e.g., per kGal -> 1e3, per MG -> 1e6, per m3 -> 1, per CCF -> 100
  tariffFamily?: "GAL" | "M3" | "CCF";
  rowIndex: number;
  rawText: string;
  ref: WaterAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: WaterAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: WaterSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: WaterAuditRef }>;
  }>;
}

const NON_MONEY_KEYS = new Set<FieldKey>([
  "REG_MIX_PCT",
  "SYS_INPUT_VOL",
  "BILLED_VOL",
  "NRW_VOL",
  "NRW_PCT",
  "TARIFF_RATE",
  "EARNED_ROE_PCT",
  "ALLOWED_ROE_PCT",
  "OM_EFF_PCT",
  "GROSS_MARGIN_PCT",
  "OP_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "CAPEX_INTENSITY_PCT",
  "FCF_CONV_PCT",
  "FFO_DEBT_PCT",
  "NET_DEBT_EBITDA",
]);

const VOLUME_KEYS = new Set<FieldKey>(["SYS_INPUT_VOL", "BILLED_VOL", "NRW_VOL"]);

export function formatWaterSubsectorLabel(sub: WaterSubsector): string {
  switch (sub) {
    case "REGULATED_WATER_UTILITIES":
      return "Regulated Water & Wastewater Utilities";
    case "WATER_TREATMENT_TECH_METERING":
      return "Water Treatment Tech & Smart Metering";
    case "DESALINATION_MUNICIPAL_CONCESSIONS":
      return "Desalination & Municipal Concessions";
    default:
      return "Water Utilities & Environmental Treatment";
  }
}

export function formatWaterMoney(v: number, currency = "USD"): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "CHF"
          ? "CHF "
          : currency === "JPY"
            ? "¥"
            : currency === "BRL"
              ? "R$"
              : "$";
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${(a / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${a.toFixed(2)}`;
}

function formatWaterRate(v: number, currency = "USD"): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "CHF"
          ? "CHF "
          : currency === "JPY"
            ? "¥"
            : currency === "BRL"
              ? "R$"
              : "$";
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a > 0 && a < 0.01) return `${sign}${sym}${a.toFixed(6)}`;
  if (a < 1) return `${sign}${sym}${a.toFixed(4)}`;
  return formatWaterMoney(v, currency);
}

function fmtNum(v: number, dec = 2): string {
  return v.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
}

function isErrorToken(raw: string): boolean {
  const s = raw.trim().toUpperCase();
  return (
    s === "#REF!" ||
    s === "#DIV/0!" ||
    s === "#VALUE!" ||
    s === "#NAME?" ||
    s === "#N/A" ||
    s === "#NUM!" ||
    s === "#NULL!" ||
    s === "#ERR!" ||
    s === "NAN" ||
    s === "INFINITY" ||
    s === "-INFINITY"
  );
}

function detectCurrencyFromText(text: string): string | undefined {
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bBRL\b|R\$/i.test(text)) return "BRL";
  if (/\bEUR\b|€/i.test(text)) return "EUR";
  if (/\bGBP\b|£/i.test(text)) return "GBP";
  if (/\bJPY\b|¥/i.test(text)) return "JPY";
  if (/\bUSD\b|\bUS\$|\$/i.test(text)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)?\s*(?:bn|b)\s*\)|\bin\s+(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)\s*(?:bn|b)\b/i.test(low)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)?\s*(?:mm|mn|m)\s*\)|\bin\s+(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)\s*(?:mm|mn|m)\b/i.test(low)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)?\s*(?:k|'000s?|000s?)\s*\)|\bin\s+(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)\s*(?:k|'000s?|000s?)\b/i.test(low)) return 1e3;
  return undefined;
}

type VolumeFamily = "GAL" | "M3" | "CCF";

function detectVolumeScaleAndFamilyFromText(text: string): { scale?: number; family?: VolumeFamily } {
  const low = text.toLowerCase();
  if (/\b(?:billion\s+gallons?|bgal|b\s*gal)\b|\(\s*(?:in\s+)?(?:bgal|billion\s+gallons?)\s*\)/i.test(low)) return { scale: 1e9, family: "GAL" };
  if (/\b(?:million\s+gallons?|mgal|m\s*gal|\bmg\b)\b|\(\s*(?:in\s+)?(?:mgal|mg|million\s+gallons?)\s*\)/i.test(low)) return { scale: 1e6, family: "GAL" };
  if (/\b(?:thousand\s+gallons?|kgal|k\s*gal)\b|\(\s*(?:in\s+)?(?:kgal|thousand\s+gallons?)\s*\)/i.test(low)) return { scale: 1e3, family: "GAL" };
  if (/\b(?:billion\s+m[³3]|bm3)\b|\(\s*(?:in\s+)?(?:bm3|billion\s+m[³3])\s*\)/i.test(low)) return { scale: 1e9, family: "M3" };
  if (/\b(?:million\s+m[³3]|mm3|mcm)\b|\(\s*(?:in\s+)?(?:mm3|mcm|million\s+m[³3])\s*\)/i.test(low)) return { scale: 1e6, family: "M3" };
  if (/\b(?:thousand\s+m[³3]|km3|ml\s*\/\s*d|\bml\b|megaliters?|megalitres?)\b|\(\s*(?:in\s+)?(?:km3|ml(?:\s*\/\s*d)?|thousand\s+m[³3])\s*\)/i.test(low)) return { scale: 1e3, family: "M3" };
  if (/\b(?:100\s+cubic\s+feet|100\s*cf|\bccf\b)\b|\(\s*(?:in\s+)?(?:ccf|100\s*cf)\s*\)/i.test(low)) return { scale: 100, family: "CCF" };
  if (/\b(?:gallons?|gal)\b/i.test(low)) return { scale: /\b(?:billions?|bn)\b/i.test(low) ? 1e9 : /\b(?:millions?|mm|mn)\b/i.test(low) ? 1e6 : /\b(?:thousands?|k|'000s?)\b/i.test(low) ? 1e3 : undefined, family: "GAL" };
  if (/\b(?:m[³3]|cubic\s+met(?:er|re)s?)\b/i.test(low)) return { scale: /\b(?:billions?|bn)\b/i.test(low) ? 1e9 : /\b(?:millions?|mm|mn)\b/i.test(low) ? 1e6 : /\b(?:thousands?|k|'000s?)\b/i.test(low) ? 1e3 : undefined, family: "M3" };
  if (/\(\s*(?:in\s+)?(?:billions?|bn)\s*\)/i.test(low)) return { scale: 1e9 };
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn)\s*\)/i.test(low)) return { scale: 1e6 };
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000s?)\s*\)/i.test(low)) return { scale: 1e3 };
  return {};
}

function detectVolumeScaleFromText(text: string): number | undefined {
  return detectVolumeScaleAndFamilyFromText(text).scale;
}

function detectTariffSpec(text: string): { divisor: number; family?: VolumeFamily; matched: boolean } {
  const low = text.toLowerCase();
  if (/(?:per|\/)\s*(?:million\s+gallons?|mgal|m\s*gal|mg\b)/i.test(low)) return { divisor: 1e6, family: "GAL", matched: true };
  if (/(?:per|\/)\s*(?:1,?000\s+(?:gal(?:lons?)?)|thousand\s+gallons?|kgal|k\s*gal)/i.test(low)) return { divisor: 1e3, family: "GAL", matched: true };
  if (/(?:per|\/)\s*(?:gallon|gal\b)/i.test(low)) return { divisor: 1, family: "GAL", matched: true };
  if (/(?:per|\/)\s*(?:million\s+m[³3]|mm3|mcm)/i.test(low)) return { divisor: 1e6, family: "M3", matched: true };
  if (/(?:per|\/)\s*(?:1,?000\s+m[³3]|thousand\s+m[³3]|km3|ml\b|megaliter|megalitre)/i.test(low)) return { divisor: 1e3, family: "M3", matched: true };
  if (/(?:per|\/)\s*(?:m[³3]|cubic\s+met(?:er|re))\b/i.test(low)) return { divisor: 1, family: "M3", matched: true };
  if (/(?:per|\/)\s*(?:100\s+cubic\s+feet|100\s*cf\b|ccf\b)/i.test(low)) return { divisor: 100, family: "CCF", matched: true };
  return { divisor: 1, matched: false };
}

function detectRowScaleOverride(label: string, key: FieldKey, sectionScale: number, volSectionScale = 1): number | undefined {
  const low = label.toLowerCase();
  if (VOLUME_KEYS.has(key)) {
    if (/\b(?:in\s+actual|exact\s+(?:gallons?|m[³3]|cubic|liters?|litres?))\b/i.test(low)) return 1;
    return detectVolumeScaleFromText(label) ?? (volSectionScale !== 1 ? volSectionScale : undefined);
  }
  if (NON_MONEY_KEYS.has(key)) return undefined;
  if (/\b(?:in\s+actual|exact\s+(?:dollars?|usd|eur|gbp))\b/i.test(low)) return 1;
  const explicit = detectMoneyScaleFromText(label);
  if (explicit !== undefined) return explicit;
  if (sectionScale !== 1) return sectionScale;
  return undefined;
}

function parseNumericToken(
  raw: string,
  isEuLocale: boolean,
): {
  value: number;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  inlineVolFamily?: VolumeFamily;
  inlineTariffDivisor?: number;
  inlineTariffFamily?: VolumeFamily;
  ccy?: string;
} | null {
  const trimmed = raw.trim();
  if (!trimmed || trimmed === "—" || trimmed === "–" || trimmed === "-" || trimmed === "N/A" || trimmed === "n/a") return null;
  if (isErrorToken(trimmed)) return null;
  const ccy = detectCurrencyFromText(trimmed);
  const fromPctString = /%$/.test(trimmed);
  const stripLeadingCcy = (txt: string) => txt.replace(/^(?:US\$|CHF|EUR|GBP|BRL|USD|JPY|R\$|\$|€|£|¥)\s*/i, "").trim();

  // RT106-02: Capture inline tariff divisor & volume unit multipliers BEFORE stripping suffixes!
  let inlineTariffDivisor: number | undefined;
  let inlineTariffFamily: VolumeFamily | undefined;
  const tariffInlineRe = /\s*(?:per\s+|\/)\s*(?:1,?000\s+(?:gallons?|gal|m[³3])|100\s*(?:cubic\s+feet|cf)|thousand\s+(?:gallons?|m[³3])|million\s+(?:gallons?|m[³3])|kgal|mgal|mg|gal(?:lons?)?|bm3|mm3|mcm|km3|m[³3]|ccf|ml|megaliters?|megalitres?)$/i;
  const tMatch = tariffInlineRe.exec(trimmed);
  if (tMatch) {
    const spec = detectTariffSpec(tMatch[0]);
    if (spec.matched) {
      inlineTariffDivisor = spec.divisor;
      inlineTariffFamily = spec.family;
    }
  }

  let inlineVolMult: number | undefined;
  let inlineVolFamily: VolumeFamily | undefined;
  const volInlineRe = /\s*(bgal|mgal|kgal|mg|bm3|mm3|mcm|km3|m[³3]|ccf|ml(?:\s*\/\s*d)?|gallons?)$/i;
  let s = trimmed
    .replace(/^[\u2212\u2013](?=\s*(?:US\$|CHF|EUR|GBP|BRL|USD|JPY|R\$|\$|€|£|¥|\d))/i, "-")
    .replace(tariffInlineRe, "")
    .replace(/\s*(?:USD|EUR|GBP|CHF|BRL|JPY)$/i, "")
    .replace(/[×xX]$/i, "");
  const vMatch = volInlineRe.exec(s);
  if (vMatch && !inlineTariffDivisor) {
    const tok = vMatch[1]!.toLowerCase();
    if (tok === "bgal") { inlineVolMult = 1e9; inlineVolFamily = "GAL"; }
    else if (tok === "mgal" || tok === "mg") { inlineVolMult = 1e6; inlineVolFamily = "GAL"; }
    else if (tok === "kgal") { inlineVolMult = 1e3; inlineVolFamily = "GAL"; }
    else if (tok === "gallons" || tok === "gallon") { inlineVolMult = 1; inlineVolFamily = "GAL"; }
    else if (tok === "bm3") { inlineVolMult = 1e9; inlineVolFamily = "M3"; }
    else if (tok === "mm3" || tok === "mcm") { inlineVolMult = 1e6; inlineVolFamily = "M3"; }
    else if (tok === "km3" || tok.startsWith("ml")) { inlineVolMult = 1e3; inlineVolFamily = "M3"; }
    else if (tok === "m3" || tok === "m³") { inlineVolMult = 1; inlineVolFamily = "M3"; }
    else if (tok === "ccf") { inlineVolMult = 100; inlineVolFamily = "CCF"; }
    s = s.replace(volInlineRe, "");
  }
  s = s.replace(/%$/, "").trim();

  s = stripLeadingCcy(s);

  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = stripLeadingCcy(s.slice(1, -1).trim());
  } else if (s.startsWith("-") || s.startsWith("\u2212")) {
    neg = true;
    s = stripLeadingCcy(s.slice(1).trim());
  } else if (s.startsWith("+")) {
    s = stripLeadingCcy(s.slice(1).trim());
  }

  let mult = inlineVolMult ?? 1;
  let hasInlineMult = inlineVolMult !== undefined;
  if (!hasInlineMult) {
    if (/\s*(?:bn|b)$/i.test(s)) {
      mult = 1e9;
      hasInlineMult = true;
      s = s.replace(/\s*(?:bn|b)$/i, "").trim();
    } else if (/\s*(?:mm|mn|m)$/i.test(s)) {
      mult = 1e6;
      hasInlineMult = true;
      s = s.replace(/\s*(?:mm|mn|m)$/i, "").trim();
    } else if (/\s*k$/i.test(s)) {
      mult = 1e3;
      hasInlineMult = true;
      s = s.replace(/\s*k$/i, "").trim();
    }
  }

  if (isEuLocale && /^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d+,\d+$/.test(s)) {
    s = s.replace(",", ".");
  } else {
    s = s.replace(/,/g, "");
  }

  if (!/^\d+(?:\.\d+)?$/.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const out = (neg ? -num : num) * mult;
  return {
    value: out === 0 ? 0 : out,
    fromPctString,
    hasInlineMult,
    inlineVolFamily,
    inlineTariffDivisor,
    inlineTariffFamily,
    ccy,
  };
}

function detectPeriodLabel(
  raw: string,
): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
  const s = raw.trim();
  if (!s || s.length > 48) return null;

  let m = /^(?:FY|CY)\s*['’]?(\d{2,4})(?:[AEF])?$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^(\d{4})\s*(?:FY|Full\s*Year|Annual)?(?:[AEF])?$/i.exec(s);
  if (m && Number(m[1]!) >= 1995 && Number(m[1]!) <= 2099) {
    const yr = Number(m[1]!);
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^Q([1-4])\s*['’]?(?:FY)?(\d{2,4})(?:[AEF])?$/i.exec(s) || /^(\d{4})\s*Q([1-4])(?:[AEF])?$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const q = Number(isYrFirst ? m[2]! : m[1]!);
    const yrRaw = isYrFirst ? m[1]! : m[2]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = /^(?:([12])H|H([12]))\s*['’]?(?:FY)?(\d{2,4})(?:[AEF])?$/i.exec(s) || /^(\d{4})\s*(?:([12])H|H([12]))$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const h = Number(isYrFirst ? m[2] || m[3] : m[1] || m[2]);
    const yrRaw = isYrFirst ? m[1]! : m[3]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `H${h} ${yr}`, ann: 2, seq: yr * 100 + (h === 1 ? 25 : 45), seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = /^(9M|6M|3M)\s*['’]?(?:FY)?(\d{2,4})$/i.exec(s);
  if (m) {
    const tag = m[1]!.toUpperCase();
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]!) : Number(m[2]!);
    const ann = tag === "9M" ? 12 / 9 : tag === "6M" ? 2 : 4;
    const seqOff = tag === "9M" ? 35 : tag === "6M" ? 25 : 10;
    return {
      label: `${tag} ${yr}`,
      ann,
      seq: yr * 100 + seqOff,
      seriesKey: tag === "6M" ? "H" : tag === "3M" ? "Q" : "YTD",
      seqStep: tag === "6M" ? yr * 2 : tag === "3M" ? yr * 4 : yr * 12 + 9,
      isYtdOrPartial: true,
    };
  }
  m = /^(?:LTM|TTM)(?:\s+(?:Q([1-4])\s*)?['’]?(\d{2,4}))?$/i.exec(s);
  if (m) {
    const yr = m[2] ? (m[2].length === 2 ? 2000 + Number(m[2]) : Number(m[2])) : 2026;
    const q = m[1] ? Number(m[1]) : 4;
    return { label: s, ann: 1, seq: yr * 100 + q * 10 + 5, seriesKey: "LTM", seqStep: yr * 4 + q, isYtdOrPartial: false };
  }
  m = /^YTD\s*['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `YTD ${yr}`, ann: 0, seq: yr * 100 + 48, seriesKey: "YTD", seqStep: yr * 100, isYtdOrPartial: true };
  }
  m = /^(?:(?:Year|Twelve\s+Months|Nine\s+Months|Six\s+Months|Three\s+Months)\s+Ended\s+)?(?:(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+)?(\d{4})$/i.exec(
    s,
  );
  if (m && Number(m[2]!) >= 1995 && Number(m[2]!) <= 2099) {
    const yr = Number(m[2]!);
    const low = s.toLowerCase();
    const moMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
    const moNum = m[1] ? (moMap[m[1].slice(0, 3).toLowerCase()] ?? 12) : 12;
    if (/three\s+months/.test(low)) {
      const q = Math.max(1, Math.min(4, Math.ceil(moNum / 3)));
      return { label: s, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
    }
    if (/six\s+months/.test(low)) {
      const halfIdx = moNum > 6 ? 1 : 0;
      return { label: s, ann: 2, seq: yr * 100 + (halfIdx === 0 ? 25 : 45), seriesKey: "H", seqStep: yr * 2 + halfIdx, isYtdOrPartial: true };
    }
    if (/nine\s+months/.test(low)) {
      return { label: s, ann: 12 / 9, seq: yr * 100 + 35, seriesKey: "YTD", seqStep: yr * 12 + 9, isYtdOrPartial: true };
    }
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  return null;
}

interface RowClass {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  isWaterSpecific?: boolean;
  negateIfPositive?: boolean;
}

function classifyWaterRow(label: string): RowClass | null {
  const low = label.trim().toLowerCase();
  if (!low) return null;
  if (/\b(?:per\s+share|\beps\b|diluted\s+shares|share\s+count|dividend\s+per\s+share|stock\s+price)\b/i.test(low)) return null;

  const hasMoneyUnitTag =
    /\(\s*(?:in\s+)?(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\bin\s+(?:us\$|chf|eur|gbp|brl|usd|jpy|r\$|\$|€|£|¥)(?:\s*(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\b|\b(?:dollars?|usd|eur|gbp|chf|jpy|brl|amount|value)\b/i.test(
      low,
    );

  // 1. Non-Revenue Water (NRW), Water Volumes & Effective Tariff (before Revenue!)
  if (/\b(?:non-?revenue\s+water|\bnrw\b|water\s+loss|unaccounted-?for\s+water|leakage)\b/i.test(low) && (/%|\b(?:ratio|rate|share|%)\b/i.test(low))) {
    if (!/\b(?:change|yoy|bps|target)\b/i.test(low)) return { key: "NRW_PCT", priority: 5, isStrongSignal: true, isWaterSpecific: true };
    return null;
  }
  if (/\b(?:non-?revenue\s+water|\bnrw\b|water\s+loss(?:\s+volume)?|unaccounted-?for\s+water(?:\s+volume)?|leakage(?:\s+volume)?)\b/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:change|yoy|bps|target)\b/i.test(low)) {
    return { key: "NRW_VOL", priority: 5, isStrongSignal: true, isWaterSpecific: true };
  }
  if (
    /\b(?:water\s+produced|system\s+input\s+volume|total\s+water\s+(?:produced|supplied|pumped)|water\s+delivered\s+to\s+system|raw\s+water\s+intake)\b/i.test(
      low,
    ) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales|cost|expense|tariff|rate|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "SYS_INPUT_VOL", priority: 5, isStrongSignal: true, isWaterSpecific: true };
  }
  if (
    /\b(?:billed\s+(?:water\s+|authorized\s+)?volume|(?:total\s+)?water\s+(?:billed|sold|sales)\s+volume|metered\s+water\s+volume|billed\s+water\s+consumption|authorized\s+consumption)\b/i.test(
      low,
    ) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|tariff|rate|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "BILLED_VOL", priority: 5, isStrongSignal: true, isWaterSpecific: true };
  }
  if (
    /\b(?:(?:average|effective|realized)\s+)?(?:water\s+)?(?:tariff|rate|revenue\s+per\s+(?:kgal|mgal|mg|1,?000\s+gal|m[³3]|ccf|ml)|price\s+per\s+(?:kgal|mgal|mg|1,?000\s+gal|m[³3]|ccf|ml))\b/i.test(
      low,
    ) &&
    !/%|\b(?:base|return|roe|interest|tax|change|growth|yoy|increase)\b/i.test(low)
  ) {
    return { key: "TARIFF_RATE", priority: 5, isStrongSignal: true, isWaterSpecific: true };
  }

  // 2. Regulated Rate Base (RCV / RAB) Rollforward (RT106-06 + RT106-17: Ofwat RCV additions/run-off/indexation & CIAC/DTL/Retirements deduction sign!)
  if (/\b(?:contributions?\s+in\s+aid\s+of\s+construction|\bciac\b)\b/i.test(low) && !/%/.test(low)) {
    return { key: "RB_OTHER_ADJ", priority: 4, additive: true, isStrongSignal: true, isWaterSpecific: true, negateIfPositive: true };
  }
  if (/\b(?:rate\s+base|regulatory\s+capital\s+value|\brcv\b|regulated\s+asset\s+base|\brab\b)\b/i.test(low) && !/%|\b(?:growth|change|yoy|return|roe|multiple)\b/i.test(low)) {
    const isWaterRb = /\b(?:rcv|water)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_RATE_BASE", priority: 5, isStrongSignal: true, isWaterSpecific: isWaterRb };
    if (/\b(?:capex|capital\s+(?:additions?|expenditures?|investment)|additions?)\b/i.test(low)) return { key: "RB_CAPEX", priority: 5, isStrongSignal: true, isWaterSpecific: isWaterRb };
    if (/\b(?:acquisitions?|tuck-?ins?|municipal\s+acq)\b/i.test(low)) return { key: "RB_ACQ", priority: 5, additive: true, isStrongSignal: true, isWaterSpecific: isWaterRb };
    if (/\b(?:depreciation|amortization|d\s*&\s*a|run-?off)\b/i.test(low)) return { key: "RB_DEPR", priority: 5, isStrongSignal: true, isWaterSpecific: isWaterRb };
    if (/\b(?:indexation|retirements?|deferred\s+tax|\bdtl\b|customer\s+advances?|adjustments?|fx|other|disposals?)\b/i.test(low)) {
      const isPureDeduct =
        /\b(?:retirements?|disposals?|deferred\s+tax|\bdtl\b|customer\s+advances?)\b/i.test(low) &&
        !/\b(?:indexation|adjustments?|fx|other)\b/i.test(low);
      return { key: "RB_OTHER_ADJ", priority: 4, additive: true, isStrongSignal: true, isWaterSpecific: isWaterRb, negateIfPositive: isPureDeduct };
    }
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_RATE_BASE", priority: 5, isStrongSignal: true, isWaterSpecific: isWaterRb };
    return { key: "END_RATE_BASE", priority: 4, isStrongSignal: true, isWaterSpecific: isWaterRb };
  }

  // 3. ROE (Earned vs Authorized / Allowed) & O&M Efficiency Ratio & FFO/Debt (RT106-17: real-world AWK/Severn Trent labels)
  if (/\b(?:authorized|allowed|regulatory)\s+(?:return\s+on\s+equity|\broe\b)\b/i.test(low) && !/\b(?:change|yoy|bps|spread)\b/i.test(low)) {
    return { key: "ALLOWED_ROE_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:earned\s+|actual\s+|regulated\s+)?(?:return\s+on\s+(?:average\s+)?(?:common\s+)?equity|\broe\b)\b/i.test(low) && !/\b(?:allowed|authorized|change|yoy|bps|spread)\b/i.test(low)) {
    return { key: "EARNED_ROE_PCT", priority: 5, isStrongSignal: false };
  }
  if (
    /\b(?:o\s*&\s*m|operations?\s*(?:&|and)\s*maintenance|operating\s*(?:&|and)\s*maintenance)(?:\s+expenses?)?\s+(?:efficiency\s+ratio|ratio|(?:as\s+(?:a\s+)?)?%\s+of\s+rev(?:enue)?)\b/i.test(
      low,
    ) &&
    !/\b(?:change|yoy|bps)\b/i.test(low)
  ) {
    return { key: "OM_EFF_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:o\s*&\s*m|operations?\s*(?:&|and)\s*maintenance|operating\s*(?:&|and)\s*maintenance)\s*(?:expenses?|costs?)?\b/i.test(low) && !/%|\b(?:ratio|efficiency|change|growth|yoy)\b/i.test(low)) {
    return { key: "OM_EXPENSE", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:ffo|funds\s+from\s+operations)\s*(?:\/|\bto\b)\s*(?:total\s+)?debt\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "FFO_DEBT_PCT", priority: 5, isStrongSignal: false };
  }
  if (/\b(?:funds\s+from\s+operations|\bffo\b)\b/i.test(low) && !/%|\/|\b(?:per\s+share|debt|ratio|payout|change|growth|yoy|affo)\b/i.test(low)) {
    return { key: "FFO", priority: 4, isStrongSignal: false };
  }

  // 4. Regulated / Water Revenue Mix % (before Revenue!)
  if (
    /\b(?:regulated\s+(?:water(?:\s*(?:&|and)\s*wastewater)?\s+)?(?:revenue|sales)?|water\s+(?:utility\s+|supply\s+)?(?:revenue|sales)?)\s+(?:(?:as\s+(?:a\s+)?)?%|mix|share)\b/i.test(
      low,
    ) &&
    !/\b(?:change|growth|yoy|bps|margin|non-?revenue)\b/i.test(low)
  ) {
    return { key: "REG_MIX_PCT", priority: 5, isStrongSignal: true, isWaterSpecific: true };
  }

  // 5. Cost of Water / Sales (before Revenue!)
  if (/\b(?:cost\s+of\s+(?:water|sales|goods\s+sold|revenues?|services?)|purchased\s+water\s+and\s+power|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "COGS", priority: 4 };
  }

  // 6. Revenue Mix (RT106-03: Combined Water & Wastewater / Water & Treatment rows NEVER misclassify into single segments!)
  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|non-?revenue|nrw|per\s+(?:kgal|mgal|mg|m[³3]|ccf|ml)|cost\s+of|volume|capex)\b/i;
  const isCombinedWaterTotal =
    /\b(?:total\s+(?:water\s*(?:&|and)\s*(?:waste\s*water|sewer(?:age)?|treatment)|(?:regulated\s+)?(?:operating\s+|net\s+)?(?:revenues?|sales))|consolidated\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|net\s+sales|operating\s+revenues?)\b/i.test(
      low,
    );
  const isCombinedWaterWastewaterRow = /\bwater\s*(?:&|and)\s*(?:waste\s*water|sewer(?:age)?)\b/i.test(low);
  if (
    (isCombinedWaterTotal || /^\s*(?:revenues?|net\s+sales)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !revExcl.test(low) &&
    (!/\b(?:treatment|metering|wastewater\s+(?:revenues?|sales)$)\b/i.test(low) ||
      /\btotal\s+water\s*(?:&|and)\s*(?:waste\s*water|sewer(?:age)?|treatment)\b/i.test(low))
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4, isWaterSpecific: isCombinedWaterWastewaterRow };
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesWaterSupply =
    (isCombinedWaterWastewaterRow ||
      (/\b(?:water\s+(?:utility|supply|service|distribution|delivery)\s+(?:revenues?|sales)|regulated\s+water\s+(?:revenues?|sales)|potable\s+water\s+(?:revenues?|sales)|desalinated\s+water\s+(?:revenues?|sales)|water\s+(?:revenues?|sales))\b/i.test(
        low,
      ) &&
        !/\b(?:waste\s*water|non-?revenue|treatment|metering)\b/i.test(low)));
  const matchesWastewater = /\b(?:waste\s*water|sewer(?:age)?|sanitation|stormwater|sludge\s+treatment)\b/i.test(low);
  const matchesTreatment =
    /\b(?:water\s+treatment|filtration|smart\s+metering|metering\s*(?:&|and)\s*analytics|infrastructure\s+services?|municipal\s+services?|membrane\s+systems?|measurement\s*(?:&|and)\s*control|military\s+services?|market-?based\s+(?:businesses?|services?)|non-?regulated\s+(?:revenues?|sales))\b/i.test(
      low,
    ) && !/\bwaste\s*water\b/i.test(low);
  const segHitCount = (matchesWaterSupply ? 1 : 0) + (matchesWastewater ? 1 : 0) + (matchesTreatment ? 1 : 0);
  if (segHitCount === 1 && /\b(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const isSpecificSub = /\b(?:desalinated|stormwater|filtration|smart\s+metering|membrane|military\s+services?)\b/i.test(low) && !isTotalSub;
    const prio = isTotalSub ? 5 : isSpecificSub ? 3 : 4;
    if (matchesWaterSupply) return { key: "WATER_REV", priority: prio, additive: isSpecificSub, isStrongSignal: true, isWaterSpecific: true };
    if (matchesWastewater) return { key: "WASTEWATER_REV", priority: prio, additive: isSpecificSub, isStrongSignal: true, isWaterSpecific: true };
    if (matchesTreatment) return { key: "TREATMENT_REV", priority: prio, additive: isSpecificSub, isStrongSignal: /\b(?:water\s+treatment|filtration|smart\s+metering|membrane)\b/i.test(low), isWaterSpecific: /\b(?:water\s+treatment|filtration|smart\s+metering|membrane)\b/i.test(low) };
  }

  // 7. Margins, Operating Income, D&A, Adj. EBITDA
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/%/.test(low) && hasMoneyUnitTag) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\b(?:(?:adj(?:usted)?\.?\s+)?operating\s+(?:income\s+|profit\s+)?margin|ebit\s+margin)\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "OP_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:ebitda\s+adj(?:ustments?)?|non-?gaap\s+adj(?:ustments?)?|restructuring\s*(?:&|and)\s*non-?recurring)\b/i.test(low) && !/%/.test(low)) {
    return { key: "EBITDA_ADJ", priority: 3 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|adjustments?|conversion|capex|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:(?:adj(?:usted)?\.?\s+)?operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/%|\/|\b(?:ev|multiple|ebitda|margin|cash\s+flow|cfo|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:rate\s+base|margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "DA", priority: 4 };
  }

  // 8. CapEx Split, CapEx Intensity, Cash Flow, Net Income, Equity & Leverage
  if (/\b(?:capex|capital\s+expenditure)\s+(?:intensity|%\s+of\s+rev|ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:growth|expansion|new\s+plant|desalination)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:rate\s+base|intensity|change|growth\s+rate|yoy)\b/i.test(low)) {
    return { key: "GROWTH_CAPEX", priority: 4 };
  }
  if (/\b(?:maintenance|renewal|replacement|pipe\s+replacement|sustaining)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:rate\s+base|intensity|change|growth|yoy)\b/i.test(low)) {
    return { key: "MAINT_CAPEX", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b|additions?\s+to\s+utility\s+plant)\b/i.test(low) && !/%|\b(?:rate\s+base|growth|maintenance|renewal|replacement|sustaining|intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?net\s+(?:income|earnings?)\b/i.test(low) && !/%|\b(?:margin|per\s+share|change|growth|yoy)\b/i.test(low)) {
    return { key: "NET_INCOME", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:(?:total\s+|average\s+)?(?:common\s+)?(?:shareholders?'?|stockholders?'?)\s+equity|common\s+equity|regulatory\s+equity)\b/i.test(low) && !/%|\b(?:return|roe|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "COMMON_EQUITY", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:ltm\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ffo|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_WATER_ISSUER_OR_TERM_RE =
  /\b(?:american\s+water(?:\s+works)?|essential\s+utilities|california\s+water\s+service|sjw\s+group|middlesex\s+water|american\s+states\s+water|artesian\s+resources|york\s+water|global\s+water\s+resources|severn\s+trent|united\s+utilities|pennon\s+group|thames\s+water|yorkshire\s+water|anglian\s+water|southern\s+water|south\s+west\s+water|sabesp\b|acea\s+s\.?p\.?a\.?|manila\s+water|xylem\b|pentair\b|veralto\b|badger\s+meter|mueller\s+water|kurita\s+water|evoqua\b|watts\s+water|zurn\s+elkay|veolia\b|suez\s+water|acciona\s+agua|consolidated\s+water|ide\s+technologies|non-?revenue\s+water|water\s+(?:&|and)\s+wastewater|desalination|water\s+utility|water\s+treatment)\b/i;

const EXPLICIT_WATER_ISSUER_ONLY_RE =
  /\b(?:american\s+water(?:\s+works)?|essential\s+utilities|california\s+water\s+service|sjw\s+group|middlesex\s+water|american\s+states\s+water|artesian\s+resources|york\s+water|global\s+water\s+resources|severn\s+trent|united\s+utilities|pennon\s+group|thames\s+water|yorkshire\s+water|anglian\s+water|southern\s+water|south\s+west\s+water|sabesp\b|acea\s+s\.?p\.?a\.?|manila\s+water|xylem\b|pentair\b|veralto\b|badger\s+meter|mueller\s+water|kurita\s+water|evoqua\b|watts\s+water|zurn\s+elkay|veolia\b|suez\s+water|acciona\s+agua|consolidated\s+water|ide\s+technologies)\b/i;

function stripPeerBenchmarkText(text: string): string {
  return text
    .replace(/\(\s*(?:peer|peers|benchmark(?:ed)?|comp(?:arable)?s?|vs\.?|versus)\b[^)]*\)/gi, " ")
    .replace(/\b(?:note\s*:\s*)?(?:benchmarked\s+against|compared\s+(?:to|with|against)|peer(?:s|\s+group|\s+comp)?s?(?:\s*:)?|vs\.?\s+peer)[^|\n;]*/gi, " ");
}

function detectWaterSubsector(bannerText: string, corpus: string): WaterSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[WaterSubsector, number]> = [
    ["REGULATED_WATER_UTILITIES", scoreFor(/\b(?:american\s+water|essential\s+utilities|california\s+water|sjw\s+group|middlesex\s+water|american\s+states\s+water|severn\s+trent|united\s+utilities|pennon|thames\s+water|yorkshire\s+water|anglian\s+water|sabesp|rate\s+base|rcv\b|rab\b|authorized\s+roe|allowed\s+roe|water\s+utility)\b/i)],
    ["WATER_TREATMENT_TECH_METERING", scoreFor(/\b(?:xylem|pentair|veralto|badger\s+meter|mueller\s+water|kurita\s+water|evoqua|watts\s+water|zurn\s+elkay|smart\s+metering|filtration|membrane|treatment\s+tech)\b/i)],
    ["DESALINATION_MUNICIPAL_CONCESSIONS", scoreFor(/\b(?:veolia|suez\s+water|acciona\s+agua|consolidated\s+water|ide\s+technologies|desalination|reverse\s+osmosis|concession)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_WATER_UTILITIES";
}

function isNonWaterSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  const cleanBanner = stripPeerBenchmarkText(bannerText).toLowerCase();
  const cleanTitle = stripPeerBenchmarkText(titleText || bannerText).toLowerCase();
  const cleanCorpus = stripPeerBenchmarkText(corpus).toLowerCase();
  const combined = `${cleanBanner} ${cleanCorpus}`;

  const NON_WATER_HARD_PATTERNS = [
    // Electric / Gas Power Utilities (handled by Pillar 38 Utility/Power!)
    /\b(?:nextera\s+energy|duke\s+energy|southern\s+company|dominion\s+energy|exelon\b|american\s+electric\s+power|pg&e\b|con\s+edison|atmos\s+energy|nisource|spire\s+inc|eversource|wec\s+energy|entergy|sempra|xcel\s+energy|national\s+grid|sse\s+plc|iberdrola|enel\b)\b/i,
    // Oilfield Produced Water / Chemical Cooling Water
    /\b(?:produced\s+water|saltwater\s+disposal|frac\s+water|bbl\s*\/\s*d|ecolab\b|cooling\s+water|boiler\s+water)\b/i,
    // Building Systems / TIC / Industrial Gases / Aerospace MRO
    /\b(?:otis\s+worldwide|kone\b|schindler|carrier\s+global|trane\s+technologies|units?\s+under\s+maintenance|sgs\s+s\.?a\.?|bureau\s+veritas|samples?\s+tested|linde\b|air\s+liquide|ge\s+aerospace|engine\s+flying\s+hours?)\b/i,
    // REITs (Note: REITs also have FFO, so distinguish REIT FFO/NOI/Occupancy from Water Utility FFO/Debt!)
    /\b(?:same-?store\s+noi|ffo\s+per\s+share|affo\s+per\s+share|self-?storage|cold-?storage|cap\s+rate|nra\s+sq\s*ft|occupancy\s+rate|prologis|public\s+storage|realty\s+income)\b/i,
    // Oil & Gas / Banks / SaaS / Airlines / Pharma
    /\b(?:barrels?\s+of\s+oil|\bboe\b|cet1\b|naic\s+rbc|annual\s+recurring\s+revenue|\barr\b|net\s+dollar\s+retention|available\s+seat\s+miles|clinical\s+trials?|wafer\s+starts)\b/i,
  ];
  const POWER_GEN_RE = /\b(?:megawatt-?hours?|\bmwh\b|kilowatt-?hours?|\bkwh\b|power\s+generation|heat\s+rate|capacity\s+factor)\b/i;
  const PRIMARY_NON_WATER_RE =
    /^\s*(?:nextera|duke\s+energy|southern\s+company|dominion|exelon|atmos|nisource|spire|eversource|wec\s+energy|entergy|sempra|xcel|national\s+grid|ecolab|permian|otis|kone|carrier|trane|sgs|bureau\s+veritas|linde|prologis|public\s+storage|realty\s+income|exxon|chevron|cloud\s+saas)\b/i;

  const hasWaterIssuer = EXPLICIT_WATER_ISSUER_ONLY_RE.test(cleanBanner);
  const hasWaterTerm = EXPLICIT_WATER_ISSUER_OR_TERM_RE.test(cleanBanner);
  const isWaterBiogasUtility = hasWaterIssuer || /\b(?:water\s+utility|rcv\b|ofwat|amp[78]|biogas|sludge|wastewater)\b/i.test(cleanBanner);

  if ((PRIMARY_NON_WATER_RE.test(cleanTitle) || PRIMARY_NON_WATER_RE.test(cleanBanner)) && !hasWaterIssuer) {
    return true;
  }
  if (NON_WATER_HARD_PATTERNS.some((re) => re.test(cleanBanner)) && !hasWaterIssuer) {
    return true;
  }
  if (POWER_GEN_RE.test(combined) && !isWaterBiogasUtility) {
    return true;
  }
  if (hasWaterIssuer) return false;
  if (hasWaterTerm) return false;
  return NON_WATER_HARD_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(
  entry: RawCellEntry,
  _key: FieldKey,
  rowUsesPoints: boolean,
  expectedPct?: number,
  rowHasUnambiguousScale = false,
): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;
  if (!rowHasUnambiguousScale && expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) <= 1.0) return entry.value * 100;
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function normalizeVolume(entry: RawCellEntry): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? 1;
  return entry.value * sc;
}

function colIndexToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function buildRowPctPointsMap(
  periods: Array<{ fields: Map<FieldKey, RawCellEntry> }>,
): Map<FieldKey, boolean> {
  const map = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "REG_MIX_PCT",
    "NRW_PCT",
    "EARNED_ROE_PCT",
    "ALLOWED_ROE_PCT",
    "OM_EFF_PCT",
    "GROSS_MARGIN_PCT",
    "OP_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "CAPEX_INTENSITY_PCT",
    "FCF_CONV_PCT",
    "FFO_DEBT_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > 1.0) {
        hasPoints = true;
        break;
      }
    }
    map.set(pk, hasPoints);
  }
  return map;
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    const grid = new Map<number, Map<number, { raw: string; num?: number; isPercentFmt?: boolean; ccy?: string; addr: string; err?: boolean }>>();
    let maxRow = 0;
    let maxCol = 0;
    const allTexts: string[] = [sheet.name];
    let euHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      const col = cell.col;
      const row = cell.row;
      maxRow = Math.max(maxRow, row);
      maxCol = Math.max(maxCol, col);
      const effVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      const rawStr = effVal !== undefined && effVal !== null ? String(effVal).trim() : "";
      if (rawStr) {
        allTexts.push(rawStr);
        if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:\.\d{3})+,\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+,\d{1,2}%?\)?$/.test(rawStr)) euHits++;
        if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:,\d{3})+\.\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+\.\d{1,2}%?\)?$/.test(rawStr)) usHits++;
      }
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw: rawStr,
        num: typeof effVal === "number" && Number.isFinite(effVal) ? effVal : undefined,
        isPercentFmt: Boolean(cell.isPercentFmt) || (typeof cell.numFmt === "string" && cell.numFmt.includes("%")),
        ccy: detectCurrencyFromText(cell.numFmt || rawStr),
        addr,
        err:
          cell.rawType === "error" ||
          cell.staleCheckStatus === "EVAL_ERROR" ||
          (typeof effVal === "number" && !Number.isFinite(effVal)) ||
          isErrorToken(rawStr),
      });
    }

    if (maxRow === 0 || maxCol === 0) continue;

    let headerRow = -1;
    let periodCols: Array<{ col: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let r = 1; r <= Math.min(maxRow, 20); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodCols = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) found.push({ col: c, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    let titleText = "";
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) titleText += (titleText ? " " : "") + cell.raw;
      }
    }
    const bannerText = `${sheet.name.replace(/[_-]+/g, " ")} ${titleText}`.trim();
    const corpus = allTexts.join(" | ");
    if (isNonWaterSheet(bannerText, corpus, titleText)) continue;

    const isEuLocale = euHits > usHits;
    const hasBannerMoneyContext =
      Boolean(detectCurrencyFromText(bannerText)) ||
      /\b(?:revenues?|sales|income|ebitda|capex|debt|rate\s+base|rcv|rab|profit|cash|equity|financial)\b/i.test(bannerText);
    const isUnitOnlyBanner =
      /\b(?:gallons?|mgal|bgal|kgal|m[³3]|mcm|mm3|ccf|volumes?|consumption)\b/i.test(bannerText) && !hasBannerMoneyContext;
    const sheetScale = isUnitOnlyBanner ? 1 : (detectMoneyScaleFromText(bannerText) ?? 1);
    const sheetVolInit = isUnitOnlyBanner ? (detectVolumeScaleFromText(bannerText) ?? 1) : 1;
    const sheetVolFamilyInit = isUnitOnlyBanner ? detectVolumeScaleAndFamilyFromText(bannerText).family : undefined;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    const seenPeriodCounts = new Map<string, number>();
    for (const pc of periodCols) seenPeriodCounts.set(pc.period, (seenPeriodCounts.get(pc.period) ?? 0) + 1);

    const periodBuckets = periodCols.map((pc) => ({
      col: pc.col,
      period: (seenPeriodCounts.get(pc.period) ?? 0) > 1 ? `${pc.period} (Col ${colIndexToLetter(pc.col)})` : pc.period,
      ann: pc.ann,
      seq: pc.seq,
      seriesKey: pc.seriesKey,
      seqStep: pc.seqStep,
      isYtdOrPartial: pc.isYtdOrPartial,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: WaterAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let currentVolScale = sheetVolInit;
    let currentVolFamily: VolumeFamily | undefined = sheetVolFamilyInit;
    let strongSignals = 0;
    let waterSpecificSignals = 0;
    const firstPeriodCol = Math.min(...periodCols.map((pc) => pc.col));

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const c1 = rowMap.get(1);
      const c2 = firstPeriodCol > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && !/^\d+$/.test(c1.raw)) label = c1.raw;
      else if (c2?.raw && !/^\d+$/.test(c2.raw)) label = c2.raw;
      else label = c1?.raw || c2?.raw || "";
      if (!label) continue;

      let hasAnyPeriodVal = false;
      for (const pb of periodBuckets) {
        const c = rowMap.get(pb.col);
        if (c && (c.num !== undefined || (c.raw && (parseNumericToken(c.raw, isEuLocale) !== null || c.err)))) {
          hasAnyPeriodVal = true;
          break;
        }
      }
      if (!hasAnyPeriodVal) {
        const isVolHeader =
          /\b(?:volumes?|gallons?|mgal|bgal|kgal|m[³3]|mcm|mm3|ccf|consumption|nrw|non-?revenue|operational)\b/i.test(label) && !detectCurrencyFromText(label);
        if (isVolHeader) {
          const vs = detectVolumeScaleAndFamilyFromText(label);
          currentVolScale = vs.scale ?? 1;
          currentVolFamily = vs.family;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentVolScale = 1;
            currentVolFamily = undefined;
          } else if (
            /\b(?:income\s+statement|profit\s*(?:&|and)\s*loss|balance\s+sheet|cash\s+flow|rate\s+base|revenue\s+mix|capex|debt|leverage|financial\s+summary)\b/i.test(
              label,
            )
          ) {
            currentSectionScale = sheetScale;
            currentVolScale = sheetVolInit;
            currentVolFamily = sheetVolFamilyInit;
          }
        }
        continue;
      }

      const cls = classifyWaterRow(label);
      if (!cls) continue;
      const { key: baseKey, priority, additive, isStrongSignal, isWaterSpecific, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;
      if (isWaterSpecific) waterSpecificSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, baseKey, currentSectionScale, currentVolScale) ??
        (!NON_MONEY_KEYS.has(baseKey) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);
      const labelVolFamily = VOLUME_KEYS.has(baseKey) ? (detectVolumeScaleAndFamilyFromText(label).family ?? currentVolFamily) : undefined;
      const labelTariffSpec = baseKey === "TARIFF_RATE" ? detectTariffSpec(label) : undefined;

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: WaterAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let hasInlineMult = false;
        let inlineVolFamily: VolumeFamily | undefined;
        let inlineTariffDivisor: number | undefined;
        let inlineTariffFamily: VolumeFamily | undefined;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            hasInlineMult = Boolean(parsed.hasInlineMult);
            inlineVolFamily = parsed.inlineVolFamily;
            inlineTariffDivisor = parsed.inlineTariffDivisor;
            inlineTariffFamily = parsed.inlineTariffFamily;
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        if (negateIfPositive && val > 0) val = -val;
        ccy = ccy || detectCurrencyFromText(label);

        // RT106-09: Promote NRW_VOL -> NRW_PCT when the cell is percent-formatted or ends with "%"
        const key: FieldKey = baseKey === "NRW_VOL" && (isPercentFmt || fromPctString) ? "NRW_PCT" : baseKey;
        const tariffDivisor =
          key === "TARIFF_RATE" ? (inlineTariffDivisor ?? (labelTariffSpec?.matched ? labelTariffSpec.divisor : 1)) : undefined;
        const tariffFamily = key === "TARIFF_RATE" ? (inlineTariffFamily ?? labelTariffSpec?.family) : undefined;
        const volFamily = VOLUME_KEYS.has(key) ? (inlineVolFamily ?? labelVolFamily) : undefined;

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          inlineVolFamily,
          ccy,
          rowScaleOverride: key === "NRW_PCT" ? undefined : rowScaleOverride,
          volFamily,
          tariffDivisor,
          tariffFamily,
          rowIndex: r,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(key, nextEntry);
        else if (priority > existing.priority) pb.fields.set(key, nextEntry);
        else if (priority === existing.priority && additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }

    const cleanBanner = stripPeerBenchmarkText(bannerText);
    const hasExplicitIssuer = EXPLICIT_WATER_ISSUER_ONLY_RE.test(cleanBanner);
    const hasExplicitTitle = EXPLICIT_WATER_ISSUER_OR_TERM_RE.test(cleanBanner);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    // RT106-04: Require at least 1 water-specific row (unless an explicit water utility issuer is in the banner!)
    if (waterSpecificSignals < 1 && !hasExplicitIssuer) continue;
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectWaterSubsector(bannerText, corpus),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    });
  }

  return tables;
}

function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const bannerParts: string[] = [];
  const allParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) { bannerParts.push(t.title); allParts.push(t.title); }
    if (t.bannerText) { bannerParts.push(t.bannerText); allParts.push(t.bannerText); }
    for (const h of t.headers) if (h) allParts.push(h);
    for (const r of t.rows) {
      allParts.push(r.label);
      for (const c of r.cells) if (c.rawText) allParts.push(c.rawText);
    }
  }
  const titleText = bannerParts.join("\n");
  const bannerText = `${(pdfDoc.fileName || "").replace(/[_-]+/g, " ")} ${titleText}`.trim();
  const fullText = allParts.join("\n");
  const cleanBanner = stripPeerBenchmarkText(bannerText);
  const cleanFull = stripPeerBenchmarkText(fullText);
  if (!fullText || isNonWaterSheet(bannerText, fullText, titleText)) return [];
  if (!EXPLICIT_WATER_ISSUER_OR_TERM_RE.test(cleanBanner) && !EXPLICIT_WATER_ISSUER_OR_TERM_RE.test(cleanFull)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: WaterAuditRef }> }>();
  let strongSignals = 0;
  let waterSpecificSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const hasTblMoneyCtx =
      Boolean(detectCurrencyFromText(tblBanner)) ||
      /\b(?:revenues?|sales|income|ebitda|capex|debt|rate\s+base|rcv|rab|profit|cash|equity|financial)\b/i.test(tblBanner);
    const isUnitOnlyTbl =
      /\b(?:volumes?|gallons?|mgal|bgal|kgal|m[³3]|mcm|mm3|ccf|consumption)\b/i.test(tblBanner) && !hasTblMoneyCtx;
    const tblScale = isUnitOnlyTbl ? moneyScale : (detectMoneyScaleFromText(tblBanner) ?? moneyScale);
    const tblVolInit = isUnitOnlyTbl ? (detectVolumeScaleFromText(tblBanner) ?? 1) : 1;
    const tblVolFamInit = isUnitOnlyTbl ? detectVolumeScaleAndFamilyFromText(tblBanner).family : undefined;
    const tblCcy = detectCurrencyFromText(tblBanner);
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;
    let currentSectionScale = tblScale;
    let currentVolScale = tblVolInit;
    let currentVolFamily: VolumeFamily | undefined = tblVolFamInit;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const hasAnyNumericCell = row.cells.some(
        (c) => c.rawText && (parseNumericToken(c.rawText, pdfDoc.detectedLocale === "EU") !== null || isErrorToken(c.rawText)),
      );
      if (!hasAnyNumericCell) {
        const isVolHeader =
          /\b(?:volumes?|gallons?|mgal|bgal|kgal|m[³3]|mcm|mm3|ccf|consumption|nrw|non-?revenue|operational)\b/i.test(row.label) && !detectCurrencyFromText(row.label);
        if (isVolHeader) {
          const vs = detectVolumeScaleAndFamilyFromText(row.label);
          currentVolScale = vs.scale ?? 1;
          currentVolFamily = vs.family;
        } else {
          const secScale = detectMoneyScaleFromText(row.label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentVolScale = 1;
            currentVolFamily = undefined;
          } else if (
            /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|rate\s+base|revenue\s+mix|capex|debt|leverage|financial\s+summary)\b/i.test(row.label)
          ) {
            currentSectionScale = tblScale;
            currentVolScale = tblVolInit;
            currentVolFamily = tblVolFamInit;
          }
        }
        continue;
      }

      const cls = classifyWaterRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.isWaterSpecific) waterSpecificSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentVolScale) ??
        (!NON_MONEY_KEYS.has(cls.key) && currentSectionScale !== moneyScale ? currentSectionScale : undefined);
      const labelVolFamily = VOLUME_KEYS.has(cls.key) ? (detectVolumeScaleAndFamilyFromText(row.label).family ?? currentVolFamily) : undefined;
      const labelTariffSpec = cls.key === "TARIFF_RATE" ? detectTariffSpec(row.label) : undefined;

      const targets =
        detectedCols.length > 0
          ? detectedCols
              .map((dc) => ({ dc, cellIdx: dc.idx - headerOffset }))
              .filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const cellText = cell.rawText ?? "";
        if (!cellText) continue;
        const ref: WaterAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, { period: dc.period, ann: dc.ann, seq: dc.seq, seriesKey: dc.seriesKey, seqStep: dc.seqStep, isYtdOrPartial: dc.isYtdOrPartial, fields: new Map(), formulaErrors: [] });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cellText)) {
          pb.formulaErrors.push({ label: row.label, raw: cellText, ref });
          continue;
        }
        const parsed = parseNumericToken(cellText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        const rawVal = cls.negateIfPositive && parsed.value > 0 ? -parsed.value : parsed.value;
        const effKey: FieldKey = cls.key === "NRW_VOL" && parsed.fromPctString ? "NRW_PCT" : cls.key;
        const tariffDivisor =
          effKey === "TARIFF_RATE" ? (parsed.inlineTariffDivisor ?? (labelTariffSpec?.matched ? labelTariffSpec.divisor : 1)) : undefined;
        const tariffFamily = effKey === "TARIFF_RATE" ? (parsed.inlineTariffFamily ?? labelTariffSpec?.family) : undefined;
        const volFamily = VOLUME_KEYS.has(effKey) ? (parsed.inlineVolFamily ?? labelVolFamily) : undefined;
        const existing = pb.fields.get(effKey);
        const nextEntry: RawCellEntry = {
          value: rawVal,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: Boolean(parsed.hasInlineMult),
          inlineVolFamily: parsed.inlineVolFamily,
          ccy: parsed.ccy || detectCurrencyFromText(row.label) || tblCcy,
          rowScaleOverride: effKey === "NRW_PCT" ? undefined : rowScaleOverride,
          volFamily,
          tariffDivisor,
          tariffFamily,
          rowIndex: ri + 1,
          rawText: cellText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(effKey, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(effKey, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label: row.label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }
  }

  const periods = [...periodMap.values()].sort((a, b) => a.seq - b.seq);
  const hasExplicitIssuer = EXPLICIT_WATER_ISSUER_ONLY_RE.test(cleanBanner);
  const hasExplicitTitle = EXPLICIT_WATER_ISSUER_OR_TERM_RE.test(cleanBanner);
  const maxMatched = periods.length > 0 ? Math.max(...periods.map((pb) => pb.fields.size)) : 0;
  if (periods.length === 0 || (waterSpecificSignals < 1 && !hasExplicitIssuer) || (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3))) return [];

  return [
    {
      sheetName: "PDF_WaterUtility_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectWaterSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runWaterUtilitiesAudit(input: WaterAuditInput, opts?: WaterAuditOptions): WaterAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "water_utility_schedule.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const warnings: string[] = [];

  let tables: ParsedSheetTable[] = [];
  if (input.xlsxModel) tables = parseXlsxSheets(input.xlsxModel, opts?.currency);
  if (tables.length === 0 && input.pdfDoc) tables = parsePdfFallback(input.pdfDoc, opts?.currency);

  if (tables.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        currency: (opts?.currency || "USD").toUpperCase(),
        subsector: "GENERAL_WATER_UTILITIES",
        subsectorLabel: formatWaterSubsectorLabel("GENERAL_WATER_UTILITIES"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: WaterAuditCheck[] = [];
  const schedule: WaterPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `WATER-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(Math.min(scale * 0.5, Math.abs(mag) * 0.005), 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const volTol = (mag: number): number => (explicitMat === 0 ? 1e-6 : Math.max(0.5, Math.abs(mag) * 0.002));

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const pushCheck = (chk: Omit<WaterAuditCheck, "id" | "currency">) => {
      checks.push({ id: nextId(), currency: ccy, ...chk });
    };

    const distinctCcys = new Set<string>([ccy]);
    for (const pb of tbl.periods) {
      for (const e of pb.fields.values()) if (e.ccy) distinctCcys.add(e.ccy.toUpperCase());
    }
    if (distinctCcys.size > 1) {
      warnings.push(`${tbl.sheetName}: Mixed currency tokens detected (${[...distinctCcys].join(", ")}); verify FX translation consistency.`);
    }

    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const periodSchedulesForTable: Array<{
      ann: number;
      seq: number;
      seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
      seqStep: number;
      sched: WaterPeriodSchedule;
      begRbRef?: WaterAuditRef;
      endRbRef?: WaterAuditRef;
      equityRef?: WaterAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): WaterAuditRef[] => {
        const out: WaterAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (e) out.push(...(e.sourceRefs ?? [e.ref]));
        }
        return out;
      };
      const getM = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeMoney(e, tbl.moneyScale) : undefined;
      };
      const getV = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeVolume(e) : undefined;
      };
      const getRaw = (k: FieldKey): number | undefined => f.get(k)?.value;
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        const usesPts = tbl.rowPctUsesPoints.get(k) ?? false;
        return e ? normalizePct(e, k, usesPts, expPct, usesPts) : undefined;
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "WATER_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent ROE, FFO/Debt & Leverage proofs.`);
      }

      const waterSupplyRevenue = getM("WATER_REV");
      const wastewaterRevenue = getM("WASTEWATER_REV");
      const treatmentServicesRevenue = getM("TREATMENT_REV");
      const totalRevenue = getM("TOTAL_REV");

      const systemInputVolume = getV("SYS_INPUT_VOL");
      const billedVolume = getV("BILLED_VOL");
      const nrwVolume = getV("NRW_VOL");
      const tariffEntry = f.get("TARIFF_RATE");
      const effectiveTariff = tariffEntry ? tariffEntry.value / (tariffEntry.tariffDivisor ?? 1) : undefined;

      const begRateBase = getM("BEG_RATE_BASE");
      const rateBaseCapex = getM("RB_CAPEX");
      const rateBaseAcquisitions = getM("RB_ACQ");
      const rateBaseDepr = getM("RB_DEPR");
      const rateBaseOtherAdj = getM("RB_OTHER_ADJ");
      const endRateBase = getM("END_RATE_BASE");

      const netIncome = getM("NET_INCOME");
      const commonEquity = getM("COMMON_EQUITY");

      const omExpense = getM("OM_EXPENSE");
      const cogs = getM("COGS");
      const grossProfit = getM("GROSS_PROFIT");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const growthCapex = getM("GROWTH_CAPEX");
      const maintenanceCapex = getM("MAINT_CAPEX");
      const totalCapex = getM("TOTAL_CAPEX");
      const operatingCashFlow = getM("CFO");
      const freeCashFlow = getM("FCF");
      const ffo = getM("FFO");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getRaw("NET_DEBT_EBITDA");

      // Strict non-negative domain guards
      const nonNegPairs: Array<[FieldKey, string, number | undefined, WaterAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["WATER_REV", "Water Supply Revenue", waterSupplyRevenue, "MONEY"],
        ["WASTEWATER_REV", "Wastewater Revenue", wastewaterRevenue, "MONEY"],
        ["TREATMENT_REV", "Treatment & Metering Revenue", treatmentServicesRevenue, "MONEY"],
        ["SYS_INPUT_VOL", "System Input Water Volume", systemInputVolume, "VOLUME"],
        ["BILLED_VOL", "Billed Water Volume", billedVolume, "VOLUME"],
        ["NRW_VOL", "Non-Revenue Water Volume", nrwVolume, "VOLUME"],
        ["TARIFF_RATE", "Effective Water Tariff", effectiveTariff, "RATE"],
        ["BEG_RATE_BASE", "Beginning Rate Base", begRateBase, "MONEY"],
        ["END_RATE_BASE", "Ending Rate Base", endRateBase, "MONEY"],
        ["COMMON_EQUITY", "Common Equity", commonEquity, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
        ["CASH", "Cash & Cash Equivalents", cashAndEquivalents, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "WATER_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${unit === "RATE" ? formatWaterRate(v, ccy) : fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            unit,
            refs: refsOf(k),
          });
        }
      }
      // RT106-08: Impossible Billed Volume > System Input Volume or NRW Volume > System Input Volume!
      if (systemInputVolume !== undefined && systemInputVolume >= 0 && billedVolume !== undefined && billedVolume > systemInputVolume + volTol(systemInputVolume)) {
        pushCheck({
          kind: "WATER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Billed Water Volume Exceeding System Input`,
          detail: `Billed Water Volume (${fmtNum(billedVolume, 0)}) exceeds System Input Volume (${fmtNum(systemInputVolume, 0)}), implying negative Non-Revenue Water.`,
          expectedValue: systemInputVolume,
          actualValue: billedVolume,
          variance: billedVolume - systemInputVolume,
          unit: "VOLUME",
          refs: refsOf("BILLED_VOL", "SYS_INPUT_VOL"),
        });
      }
      if (systemInputVolume !== undefined && systemInputVolume >= 0 && nrwVolume !== undefined && nrwVolume > systemInputVolume + volTol(systemInputVolume)) {
        pushCheck({
          kind: "WATER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Non-Revenue Water Volume Exceeding System Input`,
          detail: `Non-Revenue Water Volume (${fmtNum(nrwVolume, 0)}) exceeds System Input Volume (${fmtNum(systemInputVolume, 0)}).`,
          expectedValue: systemInputVolume,
          actualValue: nrwVolume,
          variance: nrwVolume - systemInputVolume,
          unit: "VOLUME",
          refs: refsOf("NRW_VOL", "SYS_INPUT_VOL"),
        });
      }

      // Disambiguate percentages
      const expWaterOnlyMix = waterSupplyRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (waterSupplyRevenue / totalRevenue) * 100 : undefined;
      const expRegMix =
        waterSupplyRevenue !== undefined && wastewaterRevenue !== undefined && totalRevenue && totalRevenue > 0
          ? ((waterSupplyRevenue + wastewaterRevenue) / totalRevenue) * 100
          : undefined;
      const regulatedWaterMixPct = getP("REG_MIX_PCT", expRegMix ?? expWaterOnlyMix);

      const expNrwPct =
        nrwVolume !== undefined && systemInputVolume && systemInputVolume > 0
          ? (nrwVolume / systemInputVolume) * 100
          : systemInputVolume && systemInputVolume > 0 && billedVolume !== undefined
            ? ((systemInputVolume - billedVolume) / systemInputVolume) * 100
            : undefined;
      const nrwPct = getP("NRW_PCT", expNrwPct);

      const prevPeriod = periodSchedulesForTable.find((p) => p.seriesKey === pb.seriesKey && p.seqStep === pb.seqStep - 1);
      const avgEquity = commonEquity !== undefined && prevPeriod?.sched.commonEquity !== undefined ? (prevPeriod.sched.commonEquity + commonEquity) / 2 : undefined;
      const expRoeEnd = pb.ann > 0 && netIncome !== undefined && commonEquity && commonEquity > 0 ? ((netIncome * pb.ann) / commonEquity) * 100 : undefined;
      const expRoeAvg = pb.ann > 0 && netIncome !== undefined && avgEquity && avgEquity > 0 ? ((netIncome * pb.ann) / avgEquity) * 100 : undefined;
      const earnedRoePct = getP("EARNED_ROE_PCT", expRoeEnd ?? expRoeAvg);
      const allowedRoePct = getP("ALLOWED_ROE_PCT");

      const expOmEff = omExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(omExpense) / totalRevenue) * 100 : undefined;
      const omEfficiencyPct = getP("OM_EFF_PCT", expOmEff);

      const expGm = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGm);
      const expOpMargin = operatingIncome !== undefined && totalRevenue && totalRevenue > 0 ? (operatingIncome / totalRevenue) * 100 : undefined;
      const operatingMarginPct = getP("OP_MARGIN_PCT", expOpMargin);
      const expEbMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbMargin);
      const expCapexInt = totalCapex !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(totalCapex) / totalRevenue) * 100 : undefined;
      const capexIntensityPct = getP("CAPEX_INTENSITY_PCT", expCapexInt);
      const expFcfNi = freeCashFlow !== undefined && netIncome && netIncome > 0 ? (freeCashFlow / netIncome) * 100 : undefined;
      const expFcfEb = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfNi ?? expFcfEb);
      const expFfoDebt = pb.ann > 0 && ffo !== undefined && totalDebt && totalDebt > 0 ? ((ffo * pb.ann) / totalDebt) * 100 : undefined;
      const ffoToDebtPct = getP("FFO_DEBT_PCT", expFfoDebt);

      const pctRangeGuards: Array<[FieldKey, string, number | undefined]> = [
        ["REG_MIX_PCT", "Regulated / Water Revenue Mix %", regulatedWaterMixPct],
        ["NRW_PCT", "Non-Revenue Water (NRW) %", nrwPct],
        ["ALLOWED_ROE_PCT", "Authorized / Allowed ROE %", allowedRoePct],
      ];
      for (const [k, nm, v] of pctRangeGuards) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "WATER_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, 100%] (reported ${fmtNum(v, 2)}%).`,
            expectedValue: bound,
            actualValue: v,
            variance: v - bound,
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }
      if (grossMarginPct !== undefined && grossMarginPct > 100) {
        pushCheck({
          kind: "WATER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Gross Margin > 100%`,
          detail: `Gross Margin cannot exceed 100% (reported ${fmtNum(grossMarginPct, 2)}%).`,
          expectedValue: 100,
          actualValue: grossMarginPct,
          variance: grossMarginPct - 100,
          unit: "PCT",
          refs: refsOf("GROSS_MARGIN_PCT"),
        });
      }

      // 1. WATER_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["WATER_REV", "WASTEWATER_REV", "TREATMENT_REV"];
      const distinctRevBuckets = revKeys.filter((k) => f.has(k)).length;
      if (totalRevenue !== undefined && distinctRevBuckets >= 2) {
        const expRev = (waterSupplyRevenue ?? 0) + (wastewaterRevenue ?? 0) + (treatmentServicesRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "WATER_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Water & Wastewater Revenue Mix Cross-Foot`,
          detail: ok
            ? `Water Supply + Wastewater + Treatment revenues sum to ${formatWaterMoney(expRev, ccy)}, tying Total Revenue ${formatWaterMoney(totalRevenue, ccy)}.`
            : `Segment revenues sum to ${formatWaterMoney(expRev, ccy)} vs Total Revenue ${formatWaterMoney(totalRevenue, ccy)} (variance ${formatWaterMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("WATER_REV", "WASTEWATER_REV", "TREATMENT_REV", "TOTAL_REV"),
        });
      }
      if (regulatedWaterMixPct !== undefined && (expRegMix !== undefined || expWaterOnlyMix !== undefined)) {
        const mixLblRaw = f.get("REG_MIX_PCT")?.ref.label ?? "";
        const wantsRegBoth = /\b(?:regulated|water\s*(?:&|and)\s*wastewater)\b/i.test(mixLblRaw);
        const wantsWaterOnly = /\bwater\s+(?:supply|only)\b/i.test(mixLblRaw);
        let chosenMix: number | undefined;
        if (wantsRegBoth) {
          if (expRegMix !== undefined) chosenMix = expRegMix;
          else warnings.push(`${tbl.sheetName} (${pb.period}): '${mixLblRaw}' requires both Water & Wastewater revenue; skipping mix check.`);
        } else if (wantsWaterOnly) {
          if (expWaterOnlyMix !== undefined) chosenMix = expWaterOnlyMix;
          else warnings.push(`${tbl.sheetName} (${pb.period}): '${mixLblRaw}' requires Water Supply revenue; skipping mix check.`);
        } else if (expRegMix !== undefined && expWaterOnlyMix !== undefined) {
          chosenMix =
            Math.abs(regulatedWaterMixPct - expRegMix) <= Math.abs(regulatedWaterMixPct - expWaterOnlyMix)
              ? expRegMix
              : expWaterOnlyMix;
        } else {
          chosenMix = expRegMix ?? expWaterOnlyMix;
        }
        if (chosenMix !== undefined) {
          const lbl = chosenMix === expRegMix ? "Regulated Water+Wastewater" : "Water Supply";
          const diff = regulatedWaterMixPct - chosenMix;
          const ok = Math.abs(diff) <= pctTol();
          pushCheck({
            kind: "WATER_REV_MIX_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: ${lbl} Revenue Mix % Proof`,
            detail: ok
              ? `${lbl} Mix ${fmtNum(regulatedWaterMixPct, 1)}% matches ${lbl} ÷ Total Revenue (${fmtNum(chosenMix, 1)}%).`
              : `Reported ${lbl} Mix ${fmtNum(regulatedWaterMixPct, 1)}% differs from implied ${fmtNum(chosenMix, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
            expectedValue: chosenMix,
            actualValue: regulatedWaterMixPct,
            variance: diff,
            unit: "PCT",
            refs: refsOf("WATER_REV", "WASTEWATER_REV", "TOTAL_REV", "REG_MIX_PCT"),
          });
        }
      }

      // 2. WATER_VOLUME_TARIFF_PROOF (Billed Volume × Effective Tariff = Water Supply Revenue; RT106-05: guard incompatible unit families!)
      if (billedVolume !== undefined && effectiveTariff !== undefined && waterSupplyRevenue !== undefined) {
        const billedFam = f.get("BILLED_VOL")?.volFamily;
        const tariffFam = tariffEntry?.tariffFamily;
        if (billedFam && tariffFam && billedFam !== tariffFam) {
          warnings.push(
            `${tbl.sheetName} (${pb.period}): Incompatible volume (${billedFam}) and tariff (${tariffFam}) unit families; skipping Volume × Tariff proof.`,
          );
        } else {
          const expWaterRev = billedVolume * effectiveTariff;
          const diff = waterSupplyRevenue - expWaterRev;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(waterSupplyRevenue), Math.abs(expWaterRev)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "WATER_VOLUME_TARIFF_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Water Volume × Effective Tariff Proof`,
            detail: ok
              ? `Billed Volume × Effective Tariff = ${formatWaterMoney(expWaterRev, ccy)}, tying Water Supply Revenue ${formatWaterMoney(waterSupplyRevenue, ccy)}.`
              : `Billed Volume × Effective Tariff (${formatWaterMoney(expWaterRev, ccy)}) differs from Water Supply Revenue ${formatWaterMoney(waterSupplyRevenue, ccy)} (variance ${formatWaterMoney(diff, ccy)}).`,
            expectedValue: expWaterRev,
            actualValue: waterSupplyRevenue,
            variance: diff,
            unit: "MONEY",
            refs: refsOf("BILLED_VOL", "TARIFF_RATE", "WATER_REV"),
          });
        }
      }

      // 3. WATER_NRW_LOSS_PROOF (System Input − Billed = NRW Volume & NRW % = NRW ÷ Input)
      if (systemInputVolume !== undefined && billedVolume !== undefined && nrwVolume !== undefined) {
        const expNrw = systemInputVolume - billedVolume;
        const diff = nrwVolume - expNrw;
        const ok = Math.abs(diff) <= volTol(Math.max(systemInputVolume, Math.abs(expNrw)));
        pushCheck({
          kind: "WATER_NRW_LOSS_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Non-Revenue Water (NRW) Volume Balance`,
          detail: ok
            ? `System Input − Billed Volume = NRW Volume (${fmtNum(expNrw, 0)}).`
            : `Reported NRW Volume (${fmtNum(nrwVolume, 0)}) differs from System Input − Billed (${fmtNum(expNrw, 0)}, variance ${fmtNum(diff, 0)}).`,
          expectedValue: expNrw,
          actualValue: nrwVolume,
          variance: diff,
          unit: "VOLUME",
          refs: refsOf("SYS_INPUT_VOL", "BILLED_VOL", "NRW_VOL"),
        });
      }
      if (nrwPct !== undefined && expNrwPct !== undefined) {
        const diff = nrwPct - expNrwPct;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_NRW_LOSS_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Non-Revenue Water (NRW) % Proof`,
          detail: ok
            ? `NRW ${fmtNum(nrwPct, 2)}% matches NRW Volume ÷ System Input Volume (${fmtNum(expNrwPct, 2)}%).`
            : `Reported NRW ${fmtNum(nrwPct, 2)}% differs from implied ${fmtNum(expNrwPct, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expNrwPct,
          actualValue: nrwPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SYS_INPUT_VOL", "BILLED_VOL", "NRW_VOL", "NRW_PCT"),
        });
      }

      // 4. WATER_RATE_BASE_ROLLFORWARD_PROOF
      const effRbCapex = rateBaseCapex ?? totalCapex;
      const effRbDepr = rateBaseDepr ?? depreciationAmort;
      if (begRateBase !== undefined && endRateBase !== undefined && (effRbCapex !== undefined || effRbDepr !== undefined || rateBaseAcquisitions !== undefined)) {
        const expEndRb =
          begRateBase +
          Math.abs(effRbCapex ?? 0) +
          (rateBaseAcquisitions ?? 0) -
          Math.abs(effRbDepr ?? 0) +
          (rateBaseOtherAdj ?? 0);
        const diff = endRateBase - expEndRb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endRateBase), Math.abs(expEndRb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "WATER_RATE_BASE_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Regulated Rate Base (RCV / RAB) Rollforward`,
          detail: ok
            ? `Ending Rate Base ${formatWaterMoney(endRateBase, ccy)} ties to Beg + CapEx${rateBaseAcquisitions ? " + Acq" : ""} − Depr${rateBaseOtherAdj ? " + Adj" : ""} (${formatWaterMoney(expEndRb, ccy)}).`
            : `Reported Ending Rate Base ${formatWaterMoney(endRateBase, ccy)} differs from rollforward ${formatWaterMoney(expEndRb, ccy)} (variance ${formatWaterMoney(diff, ccy)}).`,
          expectedValue: expEndRb,
          actualValue: endRateBase,
          variance: diff,
          unit: "MONEY",
          refs: refsOf(
            "BEG_RATE_BASE",
            rateBaseCapex !== undefined ? "RB_CAPEX" : "TOTAL_CAPEX",
            "RB_ACQ",
            rateBaseDepr !== undefined ? "RB_DEPR" : "DA",
            "RB_OTHER_ADJ",
            "END_RATE_BASE",
          ),
        });
      }

      // 6. WATER_ALLOWED_ROE_PROOF (Earned ROE % = Annualized Net Income ÷ Equity; RT106-13: honor explicit Ending/Average labels!)
      if (pb.ann > 0 && netIncome !== undefined && commonEquity && commonEquity > 0 && earnedRoePct !== undefined) {
        const roeLbl = f.get("EARNED_ROE_PCT")?.ref.label ?? "";
        const wantsEndEq = /\bending\b/i.test(roeLbl);
        const wantsAvgEq = /\baverage\b/i.test(roeLbl);
        const useAvgEq =
          wantsEndEq
            ? false
            : wantsAvgEq && expRoeAvg !== undefined
              ? true
              : expRoeAvg !== undefined && expRoeEnd !== undefined && Math.abs(earnedRoePct - expRoeAvg) < Math.abs(earnedRoePct - expRoeEnd);
        const chosenRoe = useAvgEq ? expRoeAvg! : expRoeEnd!;
        const eqLbl = useAvgEq ? "Average Common Equity" : "Ending Common Equity";
        const roeRefs = refsOf("NET_INCOME", "COMMON_EQUITY", "EARNED_ROE_PCT");
        if (useAvgEq && prevPeriod?.equityRef) roeRefs.unshift(prevPeriod.equityRef);
        const diff = earnedRoePct - chosenRoe;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_ALLOWED_ROE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Earned Return on Equity (ROE) Proof`,
          detail: ok
            ? `Earned ROE ${fmtNum(earnedRoePct, 2)}% matches Annualized Net Income ÷ ${eqLbl} (${fmtNum(chosenRoe, 2)}%).`
            : `Reported Earned ROE ${fmtNum(earnedRoePct, 2)}% differs from implied Annualized Net Income ÷ ${eqLbl} (${fmtNum(chosenRoe, 2)}%, variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenRoe,
          actualValue: earnedRoePct,
          variance: diff,
          unit: "PCT",
          refs: roeRefs,
        });
      }

      // 7. WATER_OM_EFFICIENCY_PROOF
      if (omExpense !== undefined && totalRevenue && totalRevenue > 0 && omEfficiencyPct !== undefined) {
        const expOm = (Math.abs(omExpense) / totalRevenue) * 100;
        const diff = omEfficiencyPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_OM_EFFICIENCY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: O&M Efficiency Ratio (O&M ÷ Revenue) Proof`,
          detail: ok
            ? `O&M Efficiency Ratio ${fmtNum(omEfficiencyPct, 2)}% matches O&M Expense ÷ Revenue (${fmtNum(expOm, 2)}%).`
            : `Reported O&M Efficiency Ratio ${fmtNum(omEfficiencyPct, 2)}% differs from implied ${fmtNum(expOm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: omEfficiencyPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OM_EXPENSE", "TOTAL_REV", "OM_EFF_PCT"),
        });
      }

      // 8. WATER_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(cogs);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "WATER_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot (Revenue − Cost of Water/Sales)`,
          detail: ok
            ? `Gross Profit ${formatWaterMoney(grossProfit, ccy)} ties to Revenue − Cost of Water/Sales (${formatWaterMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatWaterMoney(grossProfit, ccy)} differs from implied ${formatWaterMoney(expGp, ccy)} (variance ${formatWaterMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COGS", "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalRevenue && totalRevenue > 0 && grossMarginPct !== undefined) {
        const expG = (grossProfit / totalRevenue) * 100;
        const diff = grossMarginPct - expG;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Revenue (${fmtNum(expG, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expG, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expG,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // 9. WATER_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && totalRevenue && totalRevenue > 0 && operatingMarginPct !== undefined) {
        const expOm = (operatingIncome / totalRevenue) * 100;
        const diff = operatingMarginPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating (EBIT) Margin % Proof`,
          detail: ok
            ? `Operating Margin ${fmtNum(operatingMarginPct, 2)}% matches Operating Income ÷ Revenue (${fmtNum(expOm, 2)}%).`
            : `Reported Operating Margin ${fmtNum(operatingMarginPct, 2)}% differs from implied ${fmtNum(expOm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: operatingMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OP_INCOME", "TOTAL_REV", "OP_MARGIN_PCT"),
        });
      }
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || ebitdaAdjustments !== undefined)) {
        const expEb = operatingIncome + Math.abs(depreciationAmort ?? 0) + (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "WATER_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `Adjusted EBITDA ${formatWaterMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitdaAdjustments ? " + Adj" : ""} (${formatWaterMoney(expEb, ccy)}).`
            : `Reported Adjusted EBITDA ${formatWaterMoney(adjEbitda, ccy)} differs from bridge ${formatWaterMoney(expEb, ccy)} (variance ${formatWaterMoney(diff, ccy)}).`,
          expectedValue: expEb,
          actualValue: adjEbitda,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitda !== undefined && totalRevenue && totalRevenue > 0 && adjEbitdaMarginPct !== undefined) {
        const expEm = (adjEbitda / totalRevenue) * 100;
        const diff = adjEbitdaMarginPct - expEm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% matches Adj. EBITDA ÷ Revenue (${fmtNum(expEm, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEm,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 10. WATER_CAPEX_INTENSITY_PROOF
      if (totalCapex !== undefined && growthCapex !== undefined && maintenanceCapex !== undefined) {
        const mixedCapexSign = growthCapex !== 0 && maintenanceCapex !== 0 && Math.sign(growthCapex) !== Math.sign(maintenanceCapex);
        const expTot = Math.abs(growthCapex) + Math.abs(maintenanceCapex);
        const diff = Math.abs(totalCapex) - expTot;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalCapex), expTot));
        const ok = !mixedCapexSign && Math.abs(diff) <= tol;
        pushCheck({
          kind: "WATER_CAPEX_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: mixedCapexSign ? `${pb.period}: Conflicting Sign Convention in Growth vs Maintenance CapEx` : `${pb.period}: Growth + Maintenance CapEx Cross-Foot`,
          detail: mixedCapexSign
            ? `Growth CapEx (${formatWaterMoney(growthCapex, ccy)}) and Maintenance CapEx (${formatWaterMoney(maintenanceCapex, ccy)}) carry opposite signs.`
            : ok
              ? `Growth + Maintenance/Renewal CapEx (${formatWaterMoney(expTot, ccy)}) ties to Total CapEx (${formatWaterMoney(Math.abs(totalCapex), ccy)}).`
              : `Total CapEx (${formatWaterMoney(Math.abs(totalCapex), ccy)}) differs from Growth + Maintenance (${formatWaterMoney(expTot, ccy)}, variance ${formatWaterMoney(diff, ccy)}).`,
          expectedValue: expTot,
          actualValue: Math.abs(totalCapex),
          variance: diff,
          unit: "MONEY",
          refs: refsOf("GROWTH_CAPEX", "MAINT_CAPEX", "TOTAL_CAPEX"),
        });
      }
      if (totalCapex !== undefined && totalRevenue && totalRevenue > 0 && capexIntensityPct !== undefined) {
        const expCi = (Math.abs(totalCapex) / totalRevenue) * 100;
        const diff = capexIntensityPct - expCi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_CAPEX_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: CapEx Intensity % of Revenue Proof`,
          detail: ok
            ? `CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% matches Total CapEx ÷ Revenue (${fmtNum(expCi, 2)}%).`
            : `Reported CapEx Intensity ${fmtNum(capexIntensityPct, 2)}% differs from implied ${fmtNum(expCi, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCi,
          actualValue: capexIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("TOTAL_CAPEX", "TOTAL_REV", "CAPEX_INTENSITY_PCT"),
        });
      }

      // 11. WATER_FCF_CONV_PROOF
      if (operatingCashFlow !== undefined && totalCapex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(totalCapex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "WATER_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Cross-Foot`,
          detail: ok
            ? `Free Cash Flow ${formatWaterMoney(freeCashFlow, ccy)} ties to CFO − CapEx (${formatWaterMoney(expFcf, ccy)}).`
            : `Reported FCF ${formatWaterMoney(freeCashFlow, ccy)} differs from CFO − CapEx (${formatWaterMoney(expFcf, ccy)}, variance ${formatWaterMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "TOTAL_CAPEX", "FCF"),
        });
      }
      if (freeCashFlow !== undefined && fcfConversionPct !== undefined && (expFcfNi !== undefined || expFcfEb !== undefined)) {
        const fcfLbl = f.get("FCF_CONV_PCT")?.ref.label ?? "";
        const wantsEb = /\bebitda\b/i.test(fcfLbl);
        const wantsNi = /\b(?:net\s+income|earnings?|\bni\b)\b/i.test(fcfLbl);
        let chosenFcfExp: number | undefined;
        if (wantsEb) {
          if (expFcfEb !== undefined) chosenFcfExp = expFcfEb;
          else warnings.push(`${tbl.sheetName} (${pb.period}): '${fcfLbl}' requires Adj. EBITDA; skipping FCF Conversion check.`);
        } else if (wantsNi) {
          if (expFcfNi !== undefined) chosenFcfExp = expFcfNi;
          else warnings.push(`${tbl.sheetName} (${pb.period}): '${fcfLbl}' requires Net Income; skipping FCF Conversion check.`);
        } else if (expFcfNi !== undefined && expFcfEb !== undefined) {
          chosenFcfExp =
            Math.abs(fcfConversionPct - expFcfNi) <= Math.abs(fcfConversionPct - expFcfEb)
              ? expFcfNi
              : expFcfEb;
        } else {
          chosenFcfExp = expFcfNi ?? expFcfEb;
        }
        if (chosenFcfExp !== undefined) {
          const basisLbl = chosenFcfExp === expFcfNi ? "Net Income" : "Adj. EBITDA";
          const diff = fcfConversionPct - chosenFcfExp;
          const ok = Math.abs(diff) <= pctTol();
          pushCheck({
            kind: "WATER_FCF_CONV_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: FCF Conversion % (FCF ÷ ${basisLbl}) Proof`,
            detail: ok
              ? `FCF Conversion ${fmtNum(fcfConversionPct, 1)}% matches FCF ÷ ${basisLbl} (${fmtNum(chosenFcfExp, 1)}%).`
              : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 1)}% differs from implied ${fmtNum(chosenFcfExp, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
            expectedValue: chosenFcfExp,
            actualValue: fcfConversionPct,
            variance: diff,
            unit: "PCT",
            refs: refsOf("FCF", chosenFcfExp === expFcfNi ? "NET_INCOME" : "ADJ_EBITDA", "FCF_CONV_PCT"),
          });
        }
      }

      // 12. WATER_FFO_DEBT_PROOF (Moody's / S&P Regulated Utility Credit Metric)
      if (pb.ann > 0 && ffo !== undefined && totalDebt && totalDebt > 0 && ffoToDebtPct !== undefined) {
        const expFd = ((ffo * pb.ann) / totalDebt) * 100;
        const diff = ffoToDebtPct - expFd;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "WATER_FFO_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FFO / Total Debt Credit Ratio Proof`,
          detail: ok
            ? `FFO / Total Debt ${fmtNum(ffoToDebtPct, 2)}% matches Annualized FFO ÷ Total Debt (${fmtNum(expFd, 2)}%).`
            : `Reported FFO / Total Debt ${fmtNum(ffoToDebtPct, 2)}% differs from implied ${fmtNum(expFd, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFd,
          actualValue: ffoToDebtPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FFO", "TOTAL_DEBT", "FFO_DEBT_PCT"),
        });
      }

      // 13 & 14. WATER_NET_DEBT_PROOF & WATER_LEVERAGE_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "WATER_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot (Total Debt − Cash)`,
          detail: ok
            ? `Net Debt ${formatWaterMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatWaterMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatWaterMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatWaterMoney(expNd, ccy)}, variance ${formatWaterMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt > 0 && netDebtToEbitda !== undefined && netDebtToEbitda >= 0) {
        pushCheck({
          kind: "WATER_LEVERAGE_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Positive Net Leverage with Non-Positive Adj. EBITDA`,
          detail: `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× is invalid when Net Debt is positive (${formatWaterMoney(effNetDebt, ccy)}) and Adj. EBITDA is non-positive.`,
          actualValue: netDebtToEbitda,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && netDebtToEbitda !== undefined) {
        const expLev = effNetDebt / (adjEbitda * pb.ann);
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "WATER_LEVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Annualized Adj. EBITDA Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitda, 2)}× matches Net Debt ÷ Annualized Adj. EBITDA (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitda,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }

      // ── 5 Independent Subsector-Tiered AMBER Watches ──
      const effNrw = nrwPct ?? expNrwPct;
      if (effNrw !== undefined && effNrw > 20.0) {
        pushCheck({
          kind: "WATER_WATCH_NRW_LOSS",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Non-Revenue Water Leakage (> 20.0%)`,
          detail: `Non-Revenue Water (NRW) ${fmtNum(effNrw, 1)}% exceeds the 20.0% institutional utility leakage threshold.`,
          expectedValue: 20.0,
          actualValue: effNrw,
          variance: effNrw - 20.0,
          unit: "PCT",
          refs: refsOf("NRW_PCT", "NRW_VOL", "SYS_INPUT_VOL"),
        });
      }

      const effEarnedRoe = earnedRoePct ?? expRoeEnd ?? expRoeAvg;
      if (effEarnedRoe !== undefined && allowedRoePct !== undefined && effEarnedRoe < allowedRoePct - 0.5) {
        pushCheck({
          kind: "WATER_WATCH_ROE_SPREAD",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Regulatory ROE Lag (> 50 bps Below Allowed ROE)`,
          detail: `Earned ROE ${fmtNum(effEarnedRoe, 2)}% trails Authorized ROE ${fmtNum(allowedRoePct, 2)}% by ${fmtNum(allowedRoePct - effEarnedRoe, 2)} pp.`,
          expectedValue: allowedRoePct - 0.5,
          actualValue: effEarnedRoe,
          variance: effEarnedRoe - allowedRoePct,
          unit: "PCT",
          refs: refsOf("EARNED_ROE_PCT", "ALLOWED_ROE_PCT", "NET_INCOME", "COMMON_EQUITY"),
        });
      } else if (effEarnedRoe !== undefined && allowedRoePct === undefined && effEarnedRoe < 8.0) {
        pushCheck({
          kind: "WATER_WATCH_ROE_SPREAD",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sub-Benchmark Earned ROE (< 8.0%)`,
          detail: `Earned ROE ${fmtNum(effEarnedRoe, 2)}% is below the 8.0% institutional water-utility return floor.`,
          expectedValue: 8.0,
          actualValue: effEarnedRoe,
          variance: effEarnedRoe - 8.0,
          unit: "PCT",
          refs: refsOf("EARNED_ROE_PCT", "NET_INCOME", "COMMON_EQUITY"),
        });
      }

      const effOmEff = omEfficiencyPct ?? expOmEff;
      const omCeiling = tbl.subsector === "REGULATED_WATER_UTILITIES" ? 38.0 : 72.0;
      if (effOmEff !== undefined && effOmEff > omCeiling) {
        pushCheck({
          kind: "WATER_WATCH_OM_EFFICIENCY",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: O&M Efficiency Ratio Creep (> ${omCeiling.toFixed(0)}%)`,
          detail: `O&M Efficiency Ratio ${fmtNum(effOmEff, 1)}% exceeds the ${omCeiling.toFixed(0)}% ${formatWaterSubsectorLabel(tbl.subsector)} operating benchmark.`,
          expectedValue: omCeiling,
          actualValue: effOmEff,
          variance: effOmEff - omCeiling,
          unit: "PCT",
          refs: refsOf("OM_EFF_PCT", "OM_EXPENSE", "TOTAL_REV"),
        });
      }

      // RT106-18: Apply Moody's regulated utility 12% FFO/Debt floor ONLY to regulated utilities & net-debt issuers (NOT net-cash Water Tech OEMs!)
      const effFfoDebt = ffoToDebtPct ?? expFfoDebt;
      const isNetCash = effNetDebt !== undefined && effNetDebt <= 0;
      if (effFfoDebt !== undefined && effFfoDebt < 12.0 && !isNetCash && tbl.subsector !== "WATER_TREATMENT_TECH_METERING") {
        pushCheck({
          kind: "WATER_WATCH_FFO_DEBT",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FFO / Total Debt Below Credit Floor (< 12.0%)`,
          detail: `FFO / Total Debt ${fmtNum(effFfoDebt, 2)}% falls below the 12.0% Moody's/S&P investment-grade regulated water utility threshold.`,
          expectedValue: 12.0,
          actualValue: effFfoDebt,
          variance: effFfoDebt - 12.0,
          unit: "PCT",
          refs: refsOf("FFO_DEBT_PCT", "FFO", "TOTAL_DEBT"),
        });
      }

      const effLev =
        netDebtToEbitda ??
        (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCeiling = tbl.subsector === "REGULATED_WATER_UTILITIES" ? 6.0 : 3.5;
      if ((effLev !== undefined && effLev > levCeiling) || (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0)) {
        pushCheck({
          kind: "WATER_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> ${levCeiling.toFixed(1)}×)`,
          detail:
            effLev !== undefined
              ? `Net Debt / Adj. EBITDA ${fmtNum(effLev, 2)}× exceeds the ${levCeiling.toFixed(1)}× ${formatWaterSubsectorLabel(tbl.subsector)} credit ceiling.`
              : `Positive Net Debt (${formatWaterMoney(effNetDebt!, ccy)}) with non-positive Adj. EBITDA.`,
          expectedValue: levCeiling,
          actualValue: effLev,
          variance: effLev !== undefined ? effLev - levCeiling : undefined,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      const sched: WaterPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        waterSupplyRevenue,
        wastewaterRevenue,
        treatmentServicesRevenue,
        totalRevenue,
        regulatedWaterMixPct: regulatedWaterMixPct ?? expRegMix ?? expWaterOnlyMix,
        systemInputVolume,
        billedVolume,
        nrwVolume,
        nrwPct: effNrw,
        effectiveTariff,
        begRateBase,
        rateBaseCapex,
        rateBaseAcquisitions,
        rateBaseDepr,
        rateBaseOtherAdj,
        endRateBase,
        netIncome,
        commonEquity,
        earnedRoePct: effEarnedRoe,
        allowedRoePct,
        omExpense,
        omEfficiencyPct: effOmEff,
        cogs,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGm,
        operatingIncome,
        operatingMarginPct: operatingMarginPct ?? expOpMargin,
        depreciationAmort,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: adjEbitdaMarginPct ?? expEbMargin,
        growthCapex,
        maintenanceCapex,
        totalCapex,
        capexIntensityPct: capexIntensityPct ?? expCapexInt,
        operatingCashFlow,
        freeCashFlow,
        fcfConversionPct: fcfConversionPct ?? expFcfNi ?? expFcfEb,
        ffo,
        ffoToDebtPct: effFfoDebt,
        totalDebt,
        cashAndEquivalents,
        netDebt: effNetDebt,
        netDebtToEbitda: effLev,
      };
      schedule.push(sched);
      periodSchedulesForTable.push({
        ann: pb.ann,
        seq: pb.seq,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        sched,
        begRbRef: f.get("BEG_RATE_BASE")?.ref,
        endRbRef: f.get("END_RATE_BASE")?.ref,
        equityRef: f.get("COMMON_EQUITY")?.ref,
      });
    }

    // 5. Strict consecutive series-grouped Rate Base Carryforward (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endRateBase !== undefined && curr.sched.begRateBase !== undefined) {
          const diff = curr.sched.begRateBase - prev.sched.endRateBase;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.sched.begRateBase), Math.abs(prev.sched.endRateBase)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "WATER_RATE_BASE_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Rate Base Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Rate Base (${formatWaterMoney(curr.sched.begRateBase, ccy)}) matches ${prev.sched.period} Ending Rate Base (${formatWaterMoney(prev.sched.endRateBase, ccy)}).`
              : `${curr.sched.period} Beginning Rate Base (${formatWaterMoney(curr.sched.begRateBase, ccy)}) breaks from ${prev.sched.period} Ending (${formatWaterMoney(prev.sched.endRateBase, ccy)}, variance ${formatWaterMoney(diff, ccy)}).`,
            expectedValue: prev.sched.endRateBase,
            actualValue: curr.sched.begRateBase,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endRbRef, curr.begRbRef].filter((r): r is WaterAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: WaterAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  let primarySheet = latestEntry?.sheetName;
  if (tables.length > 1 && primarySheet) {
    const countPopulated = (sh: string) => {
      let n = 0;
      for (const s of schedule) {
        if (s.sheetName !== sh) continue;
        for (const [k, v] of Object.entries(s)) {
          if (v !== undefined && !["sheetName", "period", "currency", "subsector", "annualizationFactor", "seriesKey", "seqStep", "seq", "isYtdOrPartial"].includes(k)) n++;
        }
      }
      return n;
    };
    const primaryPop = countPopulated(primarySheet);
    const fullest = [...tables].sort((a, b) => countPopulated(b.sheetName) - countPopulated(a.sheetName))[0]!;
    const fullestPop = countPopulated(fullest.sheetName);
    if (fullest.sheetName !== primarySheet && fullestPop > primaryPop) {
      // RT106-22: If latest-period sheet has < 50% as many metrics as the full model sheet, anchor subsector & fallback KPIs cleanly!
      if (primaryPop * 2 < fullestPop) {
        warnings.push(
          `Multi-sheet workbook: Latest-period sheet '${primarySheet}' (${primaryPop} metrics) is sparse vs '${fullest.sheetName}' (${fullestPop} metrics); anchoring primary subsector & fallback KPIs on '${fullest.sheetName}'.`,
        );
        primarySheet = fullest.sheetName;
      } else {
        warnings.push(
          `Multi-sheet workbook: KPI summary anchored on latest-period sheet '${primarySheet}' (${primaryPop} metrics), which is sparser than '${fullest.sheetName}' (${fullestPop} metrics).`,
        );
      }
    }
  }
  const primaryLatest = [...globalSorted].reverse().find((s) => s.sheetName === primarySheet) ?? latestEntry;
  const primarySub = primaryLatest?.subsector ?? tables[0]!.subsector;
  const primaryCcy = primaryLatest?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof WaterPeriodSchedule>(k: K): WaterPeriodSchedule[K] | undefined => {
    if (!primarySheet) return undefined;
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
      if (s.sheetName !== primarySheet) continue;
      if (s[k] !== undefined) return s[k];
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: primaryCcy,
      subsector: primarySub,
      subsectorLabel: formatWaterSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue"),
      latestRegulatedWaterMixPct: latestVal("regulatedWaterMixPct"),
      latestBilledVolume: latestVal("billedVolume"),
      latestNrwPct: latestVal("nrwPct"),
      latestEndRateBase: latestVal("endRateBase"),
      latestEarnedRoePct: latestVal("earnedRoePct"),
      latestAllowedRoePct: latestVal("allowedRoePct"),
      latestOmEfficiencyPct: latestVal("omEfficiencyPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestCapexIntensityPct: latestVal("capexIntensityPct"),
      latestFreeCashFlow: latestVal("freeCashFlow"),
      latestFfoToDebtPct: latestVal("ffoToDebtPct"),
      latestNetDebtToEbitda: latestVal("netDebtToEbitda"),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdCell(text: string): string {
  return text
    .replace(/\r\n?|\n/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?")
    .replace(/\|/g, "\\|");
}

export function renderWaterUtilitiesAuditMarkdown(
  report: WaterAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Water, Wastewater & Environmental Utilities Audit Memo`,
    ``,
    `- **Source:** \`${mdCell(report.sourceName)}\``,
    `- **Subsector:** ${mdCell(m.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
  ];
  if (meta?.clientName) lines.push(`- **Client / Entity:** ${mdCell(meta.clientName)}`);
  if (meta?.engagementPeriod) lines.push(`- **Period:** ${mdCell(meta.engagementPeriod)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${mdCell(meta.reviewer)}`);
  lines.push(``);
  lines.push(`## Key Water Utility & Treatment Metrics (${ccy})`);
  lines.push(
    `- **Total Revenue:** ${m.latestTotalRevenue !== undefined ? formatWaterMoney(m.latestTotalRevenue, ccy) : "—"} · **Regulated/Water Mix:** ${m.latestRegulatedWaterMixPct !== undefined ? `${m.latestRegulatedWaterMixPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Rate Base (RCV/RAB):** ${m.latestEndRateBase !== undefined ? formatWaterMoney(m.latestEndRateBase, ccy) : "—"} · **Non-Revenue Water (NRW):** ${m.latestNrwPct !== undefined ? `${m.latestNrwPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Earned / Allowed ROE:** ${m.latestEarnedRoePct !== undefined ? `${m.latestEarnedRoePct.toFixed(2)}%` : "—"} / ${m.latestAllowedRoePct !== undefined ? `${m.latestAllowedRoePct.toFixed(2)}%` : "—"} · **O&M Efficiency:** ${m.latestOmEfficiencyPct !== undefined ? `${m.latestOmEfficiencyPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Adj. EBITDA Margin:** ${m.latestAdjEbitdaMarginPct !== undefined ? `${m.latestAdjEbitdaMarginPct.toFixed(1)}%` : "—"} · **CapEx Intensity:** ${m.latestCapexIntensityPct !== undefined ? `${m.latestCapexIntensityPct.toFixed(1)}%` : "—"} · **FFO/Debt:** ${m.latestFfoToDebtPct !== undefined ? `${m.latestFfoToDebtPct.toFixed(1)}%` : "—"} · **Net Leverage:** ${m.latestNetDebtToEbitda !== undefined ? `${m.latestNetDebtToEbitda.toFixed(2)}×` : "—"}`,
  );
  lines.push(``);
  lines.push(`## Verification Checks`);
  lines.push(`| ID | Period | Status | Proof | Detail |`);
  lines.push(`| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${mdCell(c.id)} | ${mdCell(c.period)} | **${c.status}** | ${mdCell(c.title)} | ${mdCell(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``);
    lines.push(`## Warnings`);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  return lines.join("\n");
}
