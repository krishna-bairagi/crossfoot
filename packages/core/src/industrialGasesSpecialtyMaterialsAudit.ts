/**
 * Crossfoot v11.3.0 — Commercial Engine #91:
 * Institutional Industrial Gases, Specialty Coatings, Adhesives, Water & Electronic Materials Audit Engine
 *
 * Covers global Industrial Gases Oligopoly, Specialty Coatings/Adhesives & High-Margin Formulation Compounders:
 *   Linde plc (LIN), Air Liquide (AI.PA), Air Products & Chemicals (APD), Nippon Sanso (4091.T), Messer,
 *   Ecolab (ECL), PPG Industries (PPG), AkzoNobel (AKZA), Axalta Coating Systems (AXTA), RPM International (RPM),
 *   Sika AG (SIKA), H.B. Fuller (FUL), Avery Dennison (AVY), Givaudan (GIVN), International Flavors & Fragrances (IFF),
 *   Symrise (SY1), DSM-Firmenich (DSFIR), Entegris (ENTG), DuPont Electronics & Industrial (DD).
 *
 * Deterministic Institutional Proofs (16 Core Proofs + 2 Consecutive Multi-Period Carryforwards + 5 Peer-Tiered AMBER Watches):
 *   1. IGAS_REV_MIX_PROOF: On-Site / Tonnage Gases + Merchant Liquid + Packaged / Cylinder Gases (or Specialty Segments) = Total Revenue & On-Site Mix %
 *   2. IGAS_GROWTH_BRIDGE_PROOF: Volume Growth % + Price/Mix Growth % + Energy Cost Pass-Through % (+ FX/M&A %) = Reported Revenue Growth %
 *   3. IGAS_BACKLOG_ROLLFORWARD_PROOF: Beginning Sale-of-Gas Backlog + New Project Signings − Project Start-Ups (+ FX/Adj) = Ending Backlog
 *   4. IGAS_BACKLOG_CARRYFORWARD_PROOF: Current Beginning Project Backlog = Consecutive Prior Period Ending Backlog (strict FY/Q/H seriesKey)
 *   5. IGAS_PLANT_ROLLFORWARD_PROOF: Beginning On-Site ASU Plants + Plant Start-Ups − Plant Retirements = Ending On-Site Plants
 *   6. IGAS_PLANT_CARRYFORWARD_PROOF: Current Beginning On-Site Plants = Consecutive Prior Period Ending Plants (strict FY/Q/H seriesKey)
 *   7. IGAS_ENERGY_PASSTHROUGH_PROOF: Base Revenue ex-Pass-Through = Total Revenue − Energy Cost Pass-Through; AND Energy/RawMat Cost ÷ Revenue = Energy/RawMat %
 *   8. IGAS_GROSS_MARGIN_PROOF: Total Revenue − Cost of Sales = Gross Profit & Gross Margin %
 *   9. IGAS_OP_PROFIT_PROOF: Gross Profit − R&D − SG&A = Operating Income (EBIT), R&D Intensity % & Operating Margin %
 *  10. IGAS_EBITDA_BRIDGE_PROOF: Operating Income + D&A (+ Non-GAAP Adjustments) = Adjusted EBITDA & Adj. EBITDA Margin %
 *  11. IGAS_CAPEX_SPLIT_PROOF: Growth / Backlog CapEx + Maintenance / Base CapEx = Total CapEx & CapEx Intensity % (Total CapEx ÷ Revenue)
 *  12. IGAS_FCF_CONV_PROOF: CFO − Total CapEx = Free Cash Flow & FCF Conversion % (FCF ÷ Adj. EBITDA or FCF ÷ Operating Cash Flow)
 *  13. IGAS_ROC_ROIC_PROOF: Annualized NOPAT ÷ Avg/Ending Capital Employed (Invested Capital) = Return on Capital (ROC / ROIC %)
 *  14. IGAS_DIVIDEND_COVERAGE_PROOF: Free Cash Flow ÷ Cash Dividends Paid = Dividend Coverage (×)
 *  15. IGAS_NET_DEBT_PROOF: Total Debt − Cash & Equivalents = Net Debt
 *  16. IGAS_LEVERAGE_PROOF: Net Debt ÷ Annualized Adj. EBITDA = Net Debt / Adj. EBITDA (×)
 *
 * 5 Peer-Tiered AMBER Watches:
 *   - IGAS_WATCH_PRICING: Price / Mix Growth < 0.0% (pricing power erosion)
 *   - IGAS_WATCH_EBITDA_MARGIN: Adj. EBITDA Margin < 28% (Industrial Gases) / < 16% (Coatings/Adhesives) / < 20% (Flavors/Water/Electronic Materials)
 *   - IGAS_WATCH_CAPEX_INTENSITY: CapEx Intensity > 22% (Industrial Gases) or > 7% (Coatings/Flavors/Materials)
 *   - IGAS_WATCH_ROC: Return on Capital (ROC / ROIC) < 12% (Industrial Gases/Materials) or < 10% (Coatings)
 *   - IGAS_WATCH_LEVERAGE: Net Debt / Adj. EBITDA > 3.0× (Industrial Gases) or > 3.5× (Coatings/Materials) OR Adj. EBITDA <= 0 with Net Debt > 0
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type IndGasSubsector =
  | "INDUSTRIAL_GASES_ONSITE"
  | "SPECIALTY_COATINGS_ADHESIVES"
  | "FLAVORS_WATER_ELECTRONIC_MAT"
  | "GENERAL_SPECIALTY_MATERIALS";

export type IndGasAuditCheckKind =
  | "IGAS_REV_MIX_PROOF"
  | "IGAS_GROWTH_BRIDGE_PROOF"
  | "IGAS_BACKLOG_ROLLFORWARD_PROOF"
  | "IGAS_BACKLOG_CARRYFORWARD_PROOF"
  | "IGAS_PLANT_ROLLFORWARD_PROOF"
  | "IGAS_PLANT_CARRYFORWARD_PROOF"
  | "IGAS_ENERGY_PASSTHROUGH_PROOF"
  | "IGAS_GROSS_MARGIN_PROOF"
  | "IGAS_OP_PROFIT_PROOF"
  | "IGAS_EBITDA_BRIDGE_PROOF"
  | "IGAS_CAPEX_SPLIT_PROOF"
  | "IGAS_FCF_CONV_PROOF"
  | "IGAS_ROC_ROIC_PROOF"
  | "IGAS_DIVIDEND_COVERAGE_PROOF"
  | "IGAS_NET_DEBT_PROOF"
  | "IGAS_LEVERAGE_PROOF"
  | "IGAS_WATCH_PRICING"
  | "IGAS_WATCH_EBITDA_MARGIN"
  | "IGAS_WATCH_CAPEX_INTENSITY"
  | "IGAS_WATCH_ROC"
  | "IGAS_WATCH_LEVERAGE"
  | "IGAS_DOMAIN_PROOF"
  | "IGAS_EVAL_ERROR";

export interface IndGasAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface IndGasAuditCheck {
  id: string;
  kind: IndGasAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency?: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "COUNT";
  refs: IndGasAuditRef[];
}

export interface IndGasPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: IndGasSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  // Revenue Mix & Growth Bridge
  onsiteRevenue?: number;
  merchantRevenue?: number;
  packagedRevenue?: number;
  totalRevenue?: number;
  onsiteMixPct?: number;
  volumeGrowthPct?: number;
  priceMixGrowthPct?: number;
  energyPassThroughPct?: number;
  fxMaGrowthPct?: number;
  reportedGrowthPct?: number;
  // Sale-of-Gas Backlog & On-Site Plant Rollforwards
  begBacklog?: number;
  projectSignings?: number;
  projectStartups?: number;
  backlogFxAdj?: number;
  endBacklog?: number;
  begPlants?: number;
  plantsStarted?: number;
  plantsRetired?: number;
  endPlants?: number;
  // Energy Pass-Through & Margins
  energyPassThroughRev?: number;
  baseRevenueExPassThrough?: number;
  energyRawMatCost?: number;
  energyRawMatPct?: number;
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  rdExpense?: number;
  rdIntensityPct?: number;
  sgaExpense?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  depreciationAmort?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  // CapEx Split, FCF, ROC, Dividends & Net Leverage
  growthCapex?: number;
  maintenanceCapex?: number;
  totalCapex?: number;
  capexIntensityPct?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  nopat?: number;
  investedCapital?: number;
  rocPct?: number;
  cashDividends?: number;
  dividendCoverage?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface IndGasAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: IndGasSubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestOnsiteMixPct?: number;
  latestPriceMixGrowthPct?: number;
  latestEndBacklog?: number;
  latestEndPlants?: number;
  latestGrossMarginPct?: number;
  latestOperatingMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestCapexIntensityPct?: number;
  latestFreeCashFlow?: number;
  latestFcfConversionPct?: number;
  latestRocPct?: number;
  latestDividendCoverage?: number;
  latestNetDebtToEbitda?: number;
}

export interface IndGasAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: IndGasAuditMetrics;
  schedule: IndGasPeriodSchedule[];
  checks: IndGasAuditCheck[];
  warnings: string[];
}

export interface IndGasAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface IndGasAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatIndGasSubsectorLabel(sub: IndGasSubsector): string {
  switch (sub) {
    case "INDUSTRIAL_GASES_ONSITE":
      return "Industrial Gases & On-Site Tonnage";
    case "SPECIALTY_COATINGS_ADHESIVES":
      return "Specialty Coatings, Sealants & Adhesives";
    case "FLAVORS_WATER_ELECTRONIC_MAT":
      return "Water Hygiene, Flavors & Electronic Materials";
    default:
      return "Industrial Gases & Specialty Materials";
  }
}

export function formatIndGasCurrencySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "CAD":
      return "C$";
    case "AUD":
      return "A$";
    case "CHF":
      return "CHF ";
    case "JPY":
      return "¥";
    default:
      return "$";
  }
}

export function formatIndGasMoney(val: number, ccy = "USD"): string {
  const sym = formatIndGasCurrencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(1)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtNum(v: number, dp = 2): string {
  return Number.isFinite(v)
    ? v.toLocaleString("en-US", { minimumFractionDigits: dp, maximumFractionDigits: dp })
    : "—";
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  if (/(?:^|[^A-Za-z])(?:CA|C)\$(?![A-Za-z0-9])|\bCAD\b/i.test(s)) return "CAD";
  if (/(?:^|[^A-Za-z])(?:AU|A)\$(?![A-Za-z0-9])|\bAUD\b/i.test(s)) return "AUD";
  if (/(?:^|[^A-Za-z])US\$(?![A-Za-z0-9])|\bUSD\b/i.test(s)) return "USD";
  if (/\b(?:GBP|MGBP|GBPm|BGBP|GBPb|GBPbn)\b|£/.test(s)) return "GBP";
  if (/\b(?:EUR|MEUR|EURm|BEUR|EURb|EURbn)\b|€/.test(s)) return "EUR";
  if (/\b(?:CHF|MCHF|CHFm|CHFb|CHFbn)\b/i.test(s)) return "CHF";
  if (/\b(?:JPY)\b|¥/.test(s)) return "JPY";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const s = text.replace(/\u00A0/g, " ").toLowerCase();
  if (
    /\b(?:in\s+)?(?:us\$|ca\$|au\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:billions?|bn)\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)?\s*b\s*\)|(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)\s*(?:bn|b)\b|\b(?:usdbn|eurbn|gbpbn|cadbn|audbn|beur|bgbp)\b/i.test(
      s,
    )
  ) {
    return 1e9;
  }
  if (
    /\b(?:in\s+)?(?:us\$|ca\$|au\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:millions?|mm)\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)?\s*m\s*\)|(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)\s*(?:mm|m)\b|\b(?:usdm|eurm|gbpm|cadm|audm|meur|mgbp)\b/i.test(
      s,
    )
  ) {
    return 1e6;
  }
  if (
    /\b(?:in\s+)?(?:us\$|ca\$|au\$|c\$|a\$|usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:thousands?|000s)\b|(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)\s*(?:'000s?|000s?|k)\b|'000s?\b|\(\s*(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£)?\s*k\s*\)/i.test(
      s,
    )
  ) {
    return 1e3;
  }
  return undefined;
}

function isErrorToken(raw: string): boolean {
  const s = raw.trim().toUpperCase();
  return /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)$/.test(s);
}

function parseNumericToken(
  raw: string,
  isEuLocale = false,
): { value: number; fromPctString: boolean; hasInlineMult?: boolean; ccy?: string } | null {
  if (!raw) return null;
  const orig = raw.replace(/\u00A0/g, " ").trim();
  if (!orig || orig === "-" || orig === "—" || orig === "–" || /^n\/?a$/i.test(orig) || isErrorToken(orig)) return null;
  const ccy = detectCurrencyFromText(orig);
  let s = orig;
  let neg = false;
  if (/^[−–-]\s*\((.*)\)$/.test(s)) {
    neg = true;
    s = s.replace(/^[−–-]\s*\((.*)\)$/, "$1").trim();
  } else if (/^\((.*)\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  if (/^[−–-]/.test(s)) {
    neg = true;
    s = s.replace(/^[−–-]\s*/, "");
  } else if (/^\+/.test(s)) {
    s = s.replace(/^\+\s*/, "");
  }
  s = s.replace(/^(?:US\$|CA\$|AU\$|C\$|A\$|USD|EUR|GBP|CAD|AUD|CHF|JPY|\$|€|£|¥)\s*/i, "");
  if (/^[−–-]/.test(s)) {
    neg = true;
    s = s.replace(/^[−–-]\s*/, "");
  }
  const fromPctString = /%$/.test(s);
  s = s.replace(/%$/, "").trim();
  s = s.replace(/\s*(?:x|×|plants?|facilities|sites?|units?)$/i, "").trim();

  let inlineMult = 1;
  let hasInlineMult = false;
  if (/^[\d.,\s]+(?:bn|b)$/i.test(s)) {
    inlineMult = 1e9;
    hasInlineMult = true;
    s = s.replace(/(?:bn|b)$/i, "").trim();
  } else if (/^[\d.,\s]+(?:mm|m)$/i.test(s)) {
    inlineMult = 1e6;
    hasInlineMult = true;
    s = s.replace(/(?:mm|m)$/i, "").trim();
  } else if (/^[\d.,\s]+k$/i.test(s)) {
    inlineMult = 1e3;
    hasInlineMult = true;
    s = s.replace(/k$/i, "").trim();
  }

  s = s.replace(/\s+/g, "");
  if (!s) return null;

  if (isEuLocale) {
    if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) s = s.replace(/\./g, "").replace(",", ".");
    else if (/^\d+,\d+$/.test(s)) s = s.replace(",", ".");
    else if (/^\d{1,3}(?:\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");
  } else {
    if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) s = s.replace(/,/g, "");
    else if (/^\d+,\d{1,2}$/.test(s)) s = s.replace(",", ".");
    else s = s.replace(/,/g, "");
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const val = (neg ? -num : num) * inlineMult;
  return { value: val === 0 ? 0 : val, fromPctString, hasInlineMult, ccy };
}

type FieldKey =
  | "ONSITE_REV"
  | "MERCHANT_REV"
  | "PACKAGED_REV"
  | "TOTAL_REV"
  | "ONSITE_MIX_PCT"
  | "VOL_GROWTH_PCT"
  | "PRICE_MIX_PCT"
  | "ENERGY_PT_PCT"
  | "FX_MA_PCT"
  | "REPORTED_GROWTH_PCT"
  | "BEG_BACKLOG"
  | "PROJECT_SIGNINGS"
  | "PROJECT_STARTUPS"
  | "BACKLOG_FX_ADJ"
  | "END_BACKLOG"
  | "BEG_PLANTS"
  | "PLANTS_STARTED"
  | "PLANTS_RETIRED"
  | "END_PLANTS"
  | "ENERGY_PT_REV"
  | "BASE_REV_EX_PT"
  | "ENERGY_RAWMAT_COST"
  | "ENERGY_RAWMAT_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "RD_EXPENSE"
  | "RD_INTENSITY_PCT"
  | "SGA_EXPENSE"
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
  | "NOPAT"
  | "INVESTED_CAPITAL"
  | "ROC_PCT"
  | "CASH_DIVIDENDS"
  | "DIVIDEND_COV"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

const VOLUME_OR_UNIT_KEYS = new Set<FieldKey>([
  "ONSITE_MIX_PCT",
  "VOL_GROWTH_PCT",
  "PRICE_MIX_PCT",
  "ENERGY_PT_PCT",
  "FX_MA_PCT",
  "REPORTED_GROWTH_PCT",
  "BEG_PLANTS",
  "PLANTS_STARTED",
  "PLANTS_RETIRED",
  "END_PLANTS",
  "ENERGY_RAWMAT_PCT",
  "GROSS_MARGIN_PCT",
  "RD_INTENSITY_PCT",
  "OP_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "CAPEX_INTENSITY_PCT",
  "FCF_CONV_PCT",
  "ROC_PCT",
  "DIVIDEND_COV",
  "NET_DEBT_EBITDA",
]);

function detectRowScaleOverride(label: string, key: FieldKey, sheetMoneyScale: number): number | undefined {
  if (VOLUME_OR_UNIT_KEYS.has(key)) return undefined;
  const s = label.replace(/\u00A0/g, " ").toLowerCase();
  if (/\b(?:actual|in\s+dollars|exact)\b/i.test(s) && !/millions?|billions?|thousands?/i.test(s)) return 1;
  const explicit = detectMoneyScaleFromText(label);
  if (explicit !== undefined && explicit !== sheetMoneyScale) return explicit;
  return undefined;
}

function detectPeriodLabel(
  raw: string,
): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
  const s = raw.replace(/\u00A0/g, " ").trim();
  if (!s) return null;
  let m =
    s.match(/^Q([1-4])\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})(?:[AEFP])?$/i) ||
    s.match(/^([1-4])Q\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const q = Number(m[1]);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(?:FY|CY)?\s*['’]?(\d{2,4})[-/\s]*Q([1-4])(?:[AEFP])?$/i);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    const q = Number(m[2]);
    return { label: s, ann: 4, seq: yr * 100 + q * 3, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^Three\s+Months?\s+Ended\s+(\w+)\s+\d{1,2},?\s*(\d{4})$/i);
  if (m) {
    const yr = Number(m[2]);
    const mo = (m[1] ?? "").toLowerCase().slice(0, 3);
    const moMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
    const moNum = moMap[mo] ?? 12;
    const q = Math.ceil(moNum / 3);
    return { label: s, ann: 4, seq: yr * 100 + moNum, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(Six|Nine)\s+Months?\s+Ended\s+(\w+)\s+\d{1,2},?\s*(\d{4})$/i);
  if (m) {
    const isSix = m[1]!.toLowerCase() === "six";
    const yr = Number(m[3]);
    const mo = (m[2] ?? "").toLowerCase().slice(0, 3);
    const moMap: Record<string, number> = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
    const moNum = moMap[mo] ?? (isSix ? 6 : 9);
    return {
      label: s,
      ann: isSix ? 2 : 12 / 9,
      seq: yr * 100 + moNum,
      seriesKey: isSix ? "H" : "YTD",
      seqStep: isSix ? yr * 2 + (moNum > 6 ? 1 : 0) : yr * 12 + moNum,
      isYtdOrPartial: true,
    };
  }
  m = s.match(/^(?:FY|CY)\s*['’]?(\d{2,4})[-/](\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(?:FY|CY)\s*['’]?(\d{2,4})(?:[AEFP])?$/i);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(?:Year|5[23]\s+Weeks?)\s+Ended\s+(?:\w+\s+\d{1,2},?\s*)?(\d{4})$/i);
  if (m) {
    const yr = Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^(20\d{2}|19\d{2})(?:[AEFP])?$/);
  if (m) {
    const yr = Number(m[1]);
    return { label: s, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = s.match(/^([12])H\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})$/i) || s.match(/^H([12])\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})$/i);
  if (m) {
    const h = Number(m[1]);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    return { label: s, ann: 2, seq: yr * 100 + h * 6, seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = s.match(/^(9M|6M|3M|YTD)\s*(?:FY|CY)?[-/\s]*['’]?(\d{2,4})$/i);
  if (m) {
    const tag = m[1]!.toUpperCase();
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]) : Number(m[2]);
    const ann = tag === "9M" ? 12 / 9 : tag === "6M" ? 2 : tag === "3M" ? 4 : 0;
    const seqOff = tag === "9M" ? 9 : tag === "6M" ? 6 : tag === "3M" ? 3 : 45;
    const stepOff = tag === "9M" ? 9 : tag === "6M" ? 6 : tag === "3M" ? 3 : 11;
    return { label: s, ann, seq: yr * 100 + seqOff, seriesKey: "YTD", seqStep: yr * 12 + stepOff, isYtdOrPartial: true };
  }
  m = s.match(/^(?:LTM|TTM)\b/i);
  if (m) return { label: s, ann: 1, seq: 209912, seriesKey: "LTM", seqStep: 2099, isYtdOrPartial: false };
  return null;
}

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex?: number;
  rawText: string;
  ref: IndGasAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: IndGasAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: IndGasSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: IndGasAuditRef }>;
  }>;
}

function classifyIndGasRow(label: string): { key: FieldKey; priority: number; additive?: boolean; isStrongSignal?: boolean; negateIfPositive?: boolean } | null {
  const low = label.replace(/\u00A0/g, " ").trim().toLowerCase();
  if (!low) return null;

  const hasMoneyUnitTag =
    /\$|€|£|\b(?:dollars?|amount)\b|\(\s*(?:m|mm|k|b|bn|usdm|eurm|gbpm)\s*\)/i.test(low) ||
    detectMoneyScaleFromText(low) !== undefined;

  // 1. Revenue Growth Bridge (Volume + Price/Mix + Energy Pass-Through + FX/M&A = Reported Growth %)
  if (/\b(?:volume(?:\s*(?:&|and)\s*mix)?\s+growth|underlying\s+volume\s+(?:growth|change))\b/i.test(low) && !hasMoneyUnitTag) {
    return { key: "VOL_GROWTH_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:price(?:\s*(?:\/|&|and)\s*mix)?\s+(?:growth|realization|impact|change)|pricing\s+growth)\b/i.test(low) && !hasMoneyUnitTag) {
    return { key: "PRICE_MIX_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:energy|cost)\s+pass-?through\b/i.test(low) && (/%|\b(?:growth|impact|change|bridge)\b/i.test(low)) && !/\b(?:revenue|sales|dollars?|amount)\b/i.test(low) && !hasMoneyUnitTag) {
    return { key: "ENERGY_PT_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:fx(?:\s*(?:\/|&|and)\s*m&a)?|currency(?:\s*(?:\/|&|and)\s*m&a)?)\s+(?:impact|growth|change|translation)\b/i.test(low) && !/\bbacklog\b/i.test(low) && !hasMoneyUnitTag) {
    return { key: "FX_MA_PCT", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:reported|total)\s+(?:revenue|sales)\s+growth\b/i.test(low) && !hasMoneyUnitTag) {
    return { key: "REPORTED_GROWTH_PCT", priority: 4, isStrongSignal: false };
  }

  // 2. Energy Cost Pass-Through Revenue & Base Revenue ex-Pass-Through & Energy/RawMat Cost %
  if (/\b(?:base\s+(?:revenue|sales)\s+ex-?pass-?through|(?:revenue|sales)\s+ex(?:cluding)?\s+(?:energy\s+)?pass-?through)\b/i.test(low) && !/%/.test(low)) {
    return { key: "BASE_REV_EX_PT", priority: 4, isStrongSignal: true };
  }
  if (
    (/\b(?:energy\s+cost\s+pass-?through|energy\s+pass-?through)\s+(?:revenues?|sales|amount)\b/i.test(low) ||
      /^\s*energy\s+(?:cost\s+)?pass-?through\s*(?:\([^)]*\))?$/i.test(low)) &&
    !/%|\b(?:growth|impact|bridge)\b/i.test(low)
  ) {
    return { key: "ENERGY_PT_REV", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:energy\s*(?:&|and)\s*raw\s+materials?|power\s*(?:&|and)\s*feedstock|raw\s+materials?)\b/i.test(low) && /%|\bof\s+(?:revenue|sales)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "ENERGY_RAWMAT_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:energy\s*(?:&|and)\s*raw\s+material|power\s*(?:&|and)\s*feedstock|raw\s+material)\s+costs?\b/i.test(low) && !/%|\b(?:pass-?through|change|growth|yoy)\b/i.test(low)) {
    return { key: "ENERGY_RAWMAT_COST", priority: 4, isStrongSignal: /\b(?:energy|feedstock)\b/i.test(low) };
  }

  // 3. Sale-of-Gas Project Backlog Rollforward (handle Backlog Signings/FX/Cancellations & monetary Plant Start-Ups BEFORE generic END_BACKLOG / PLANTS!)
  if (
    /\b(?:new\s+)?(?:project|sale-?of-?gas|sog)(?:\s+backlog)?\b.*\b(?:signings?|additions?|wins?|bookings?)\b/i.test(low) &&
    !/%|\b(?:change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "PROJECT_SIGNINGS", priority: 4, isStrongSignal: /\b(?:sale-?of-?gas|sog)\b/i.test(low) };
  }
  if (
    (/\b(?:project|backlog|sale-?of-?gas)\s+(?:start-?ups?|commercializations?|completions?)\b/i.test(low) ||
      (/\b(?:on-?site|asu)\s+plant\s+start-?ups?\b/i.test(low) && hasMoneyUnitTag)) &&
    !/%|\b(?:count|number|change|growth|yoy)\b/i.test(low) &&
    (hasMoneyUnitTag || !/\bplants?\b/i.test(low))
  ) {
    return { key: "PROJECT_STARTUPS", priority: 4, isStrongSignal: /\b(?:sale-?of-?gas|on-?site|asu)\b/i.test(low) };
  }
  if (/\bbacklog\b/i.test(low) && /\b(?:fx|foreign\s+exchange|adjustments?|revaluations?|cancellations?)\b/i.test(low) && !/%/.test(low)) {
    const isCancelOnly = /\bcancellations?\b/i.test(low) && !/\b(?:fx|foreign\s+exchange|adjustments?|revaluations?)\b/i.test(low);
    return { key: "BACKLOG_FX_ADJ", priority: 4, additive: true, isStrongSignal: false, negateIfPositive: isCancelOnly };
  }
  if (/\b(?:sale-?of-?gas|sog|project|contracted)\s+backlog\b/i.test(low) && !/%|\b(?:capex|signings?|additions?|start-?ups?|fx|cancellations?|change|growth|yoy)\b/i.test(low)) {
    const isSog = /\b(?:sale-?of-?gas|sog)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_BACKLOG", priority: 4, isStrongSignal: isSog };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_BACKLOG", priority: 4, isStrongSignal: isSog };
    return { key: "END_BACKLOG", priority: 3, isStrongSignal: isSog };
  }

  // 4. On-Site / ASU Plant Count Rollforward (exclude monetary/currency-tagged rows & allow optional "gas/gases"!)
  if (
    /\b(?:on-?site|asu|air\s+separation|hydrogen|hyco)\s+(?:gas(?:es)?\s+)?(?:plants?|units?|facilities)\b/i.test(low) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:revenue|sales|backlog|capex|cost|change|growth|yoy)\b/i.test(low)
  ) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_PLANTS", priority: 4, isStrongSignal: true };
    if (/\b(?:started|start-?ups?|added|new|commissioned)\b/i.test(low)) return { key: "PLANTS_STARTED", priority: 4, isStrongSignal: true };
    if (/\b(?:retired|retirements?|closed|decommissioned|divested)\b/i.test(low)) return { key: "PLANTS_RETIRED", priority: 4, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_PLANTS", priority: 4, isStrongSignal: true };
    return { key: "END_PLANTS", priority: 3, isStrongSignal: true };
  }

  // 5. On-Site / Take-or-Pay Mix %
  if (
    /\b(?:on-?site|tonnage|take-?or-?pay)(?:\s+(?:gas|gases|revenue|sales))?\s+(?:(?:as\s+(?:a\s+)?)?%|mix|share)\b/i.test(low) ||
    (/\b(?:on-?site|tonnage)\s+(?:revenues?|sales)\b/i.test(low) && /%/.test(low))
  ) {
    if (!/\b(?:change|growth|yoy|bps|margin)\b/i.test(low)) {
      return { key: "ONSITE_MIX_PCT", priority: 4, isStrongSignal: true };
    }
    return null;
  }

  // 6. Cost of Sales (match BEFORE Total Revenue!)
  if (/\b(?:cost\s+of\s+(?:sales|goods\s+sold|revenues?|products?\s+sold)|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "COGS", priority: 4 };
  }

  // 7. Revenue Mix (reject cross-segment combo subtotals like "Total On-Site & Merchant Revenue"!)
  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|backlog|capex|pass-?through|ex-?pass-?through|plants?)\b/i;
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesOnsite = /\b(?:on-?site|tonnage|large\s+industries|performance\s+coatings|industrial\s+water|fragrance\s*(?:&|and)\s*beauty|microcontamination\s+control)\b/i.test(low);
  const matchesMerchant = /\b(?:merchant(?:\s+liquid)?|industrial\s+merchant|industrial\s+coatings|adhesives?\s*(?:&|and)\s*sealants?|taste\s*(?:&|and)\s*wellbeing|materials\s+solutions)\b/i.test(low);
  const matchesPackaged = /\b(?:packaged(?:\s+gases)?|cylinder\s+gases|healthcare\s+gases|electronics\s+gases|engineering\s*(?:&|and)\s*other|other\s+specialty\s+materials)\b/i.test(low);
  const segHitCount = (matchesOnsite ? 1 : 0) + (matchesMerchant ? 1 : 0) + (matchesPackaged ? 1 : 0);
  if (segHitCount === 1 && /\b(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    if (matchesOnsite) return { key: "ONSITE_REV", priority: isTotalSub ? 5 : 4, additive: false, isStrongSignal: true };
    if (matchesMerchant) return { key: "MERCHANT_REV", priority: isTotalSub ? 5 : 4, additive: false, isStrongSignal: true };
    if (matchesPackaged) {
      return {
        key: "PACKAGED_REV",
        priority: isTotalSub ? 4 : 3,
        additive: !isTotalSub,
        isStrongSignal: /\b(?:packaged|cylinder|electronics\s+gases)\b/i.test(low),
      };
    }
  }
  if (
    (/\b(?:total\s+(?:net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+sales|total\s+revenues?)\b/i.test(low) ||
      /^\s*revenues?\s*(?:\([^)]*\))?$/i.test(low)) &&
    segHitCount === 0 &&
    !/%|\b(?:on-?site|tonnage|merchant|packaged|pass-?through|ex-?pass-?through|margin|growth|change|yoy|bps|cost\s+of|cogs)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 4 : 3 };
  }

  // 8. Gross Profit, R&D, SG&A, NOPAT, EBIT & Adj. EBITDA
  if (
    /\bgross\s+(?:profit\s+)?margin\b/i.test(low) &&
    !/%/.test(low) &&
    (/\(\s*(?:us\$|ca\$|au\$|c\$|a\$|\$|€|£|usd|eur|gbp)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|bn|b|'000s?))?\s*\)|\b(?:dollars?|amount)\b/i.test(
      low,
    ) ||
      detectMoneyScaleFromText(low) !== undefined)
  ) {
    return { key: "GROSS_PROFIT", priority: 4 };
  }
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)\s+(?:intensity|%|\(%\)|as\s+a?\s*%)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "RD_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "RD_EXPENSE", priority: 4 };
  }
  if (/\b(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:ratio|margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "SGA_EXPENSE", priority: 4 };
  }
  if (/\b(?:operating\s+(?:income\s+)?margin|ebit\s+margin)\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "OP_MARGIN_PCT", priority: 4 };
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  if (/\b(?:ebitda\s+adj(?:ustments?)?|non-?gaap\s+adj(?:ustments?)?)\b/i.test(low) && !/%/.test(low)) return { key: "EBITDA_ADJ", priority: 3 };
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\b(?:margin|ratio|debt|leverage|adjustments?|conversion|ebitdar|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:nopat|net\s+operating\s+profit\s+after\s+tax|after-?tax\s+operating\s+income)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "NOPAT", priority: 4 };
  }
  if (/\b(?:operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/%|\b(?:margin|cash\s+flow|cfo|after-?tax|nopat|before\s+d\s*&\s*a|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "DA", priority: 3 };
  }

  // 9. CapEx Split (match "Total Capital Expenditures (...)" BEFORE sub-components; allow additive Growth/Backlog CapEx & "CapEx — Growth"!)
  if (/\b(?:capex|capital\s+expenditures?)\s+(?:intensity|%|\(%\)|as\s+a?\s*%)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  }
  if (/^\s*total\s+(?:capital\s+expenditures?|capex)\b/i.test(low) && !/%|\b(?:intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: 5 };
  }
  if (
    (/\b(?:growth|backlog|expansion|sale-?of-?gas)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) ||
      /\b(?:capex|capital\s+expenditures?)\s*[—–-]\s*(?:growth|backlog|expansion)\b/i.test(low)) &&
    !/%|\b(?:intensity|ratio|change|yoy|ex-?backlog)\b/i.test(low)
  ) {
    return { key: "GROWTH_CAPEX", priority: 4, additive: !isTotalSub, isStrongSignal: /\b(?:backlog|sale-?of-?gas)\b/i.test(low) };
  }
  if (
    (/\b(?:maintenance|base|sustaining)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) ||
      /\b(?:capex|capital\s+expenditures?)\s*[—–-]\s*(?:maintenance|base|sustaining)\b/i.test(low)) &&
    !/%|\b(?:intensity|ratio|change|yoy)\b/i.test(low)
  ) {
    return { key: "MAINT_CAPEX", priority: 4, additive: !isTotalSub };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) && !/%|\b(?:growth|backlog|expansion|maintenance|base|sustaining|intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy)\b/i.test(low)) return { key: "FCF", priority: 4 };
  if (/\b(?:return\s+on\s+(?:average\s+)?capital(?:\s+employed)?|\broc\b|\broce\b|\broace\b|\broic\b|return\s+on\s+invested\s+capital)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "ROC_PCT", priority: 4 };
  }
  if (/\b(?:invested\s+capital|capital\s+employed|average\s+(?:invested\s+capital|capital\s+employed))\b/i.test(low) && !/%|\b(?:return|roc|roce|roace|roic|change|growth|yoy)\b/i.test(low)) {
    return { key: "INVESTED_CAPITAL", priority: 4 };
  }
  if (/\bdividend\s+coverage(?:\s+ratio)?\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) return { key: "DIVIDEND_COV", priority: 4 };
  if (/\b(?:cash\s+dividends?(?:\s+paid)?|dividends?\s+paid)\b/i.test(low) && !/%|\b(?:per\s+share|yield|coverage|payout|change|growth|yoy)\b/i.test(low)) {
    return { key: "CASH_DIVIDENDS", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:ltm\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_IGAS_ISSUER_OR_TERM_RE =
  /\b(?:linde(?!\s+home)|air\s+liquide|air\s+products|nippon\s+sanso|messer|ecolab|ppg(?:\s+industries)?|akzonobel|axalta|rpm\s+international|sika(?:\s+ag)?|h\.?\s*b\.?\s*fuller|avery\s+dennison|givaudan|international\s+flavors|\biff\b|symrise|dsm-?firmenich|entegris|dupont\s+electronics|industrial\s+gases|sale-?of-?gas\s+backlog|on-?site\s+(?:gas|gases|tonnage|asu|hydrogen)|energy\s+cost\s+pass-?through|packaged\s+gases)\b/i;

function detectIndGasSubsector(bannerText: string, corpus: string): IndGasSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[IndGasSubsector, number]> = [
    ["INDUSTRIAL_GASES_ONSITE", scoreFor(/\b(?:linde|air\s+liquide|air\s+products|nippon\s+sanso|messer|industrial\s+gases|sale-?of-?gas|on-?site|tonnage|asu|packaged\s+gases|energy\s+cost\s+pass-?through)\b/i)],
    ["SPECIALTY_COATINGS_ADHESIVES", scoreFor(/\b(?:ppg|akzonobel|axalta|rpm\s+international|sika|h\.?\s*b\.?\s*fuller|avery\s+dennison|coatings?|adhesives?|sealants?)\b/i)],
    ["FLAVORS_WATER_ELECTRONIC_MAT", scoreFor(/\b(?:ecolab|givaudan|international\s+flavors|\biff\b|symrise|dsm-?firmenich|entegris|dupont\s+electronics|fragrance|flavors?|water\s+hygiene|electronic\s+materials)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_SPECIALTY_MATERIALS";
}

function isNonIndGasSheet(bannerText: string, corpus: string): boolean {
  const bannerLow = bannerText.toLowerCase();
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  const NON_IGAS_PATTERNS = [
    // Commodity Chemicals / Oil Refining / Petrochemicals (Pillar 49)
    /\b(?:crack\s+spread|3-?2-?1\s+crack|refining\s+throughput|barrels\s+per\s+day|\bbpd\b|ethylene\s+cracker|naphtha|valero|marathon\s+petroleum|phillips\s+66|lyondellbasell|dow\s+inc|westlake|exxonmobil|chevron|\bbasf\b|celanese|eastman\s+chemical|\bolin\b|huntsman|chemours|cf\s+industries|nutrien|albemarle|solvay|evonik|covestro)\b/i,
    // Regulated Utilities / Power, Packaging, EPC, CPG, WFE Semis
    /\b(?:nextera|duke\s+energy|consolidated\s+edison|southern\s+company|pg&e|regulated\s+utility|rate\s+base|allowed\s+roe|megawatt)\b/i,
    /\b(?:amcor|ball\s+corp|crown\s+holdings|westrock|international\s+paper|berry\s+global|sealed\s+air|corrugated|containerboard)\b/i,
    /\b(?:jacobs\s+solutions|fluor\b|quanta\s+services|aecom|mastec|engineering\s*(?:&|and)\s*construction)\b/i,
    /\b(?:procter\s*(?:&|and)\s*gamble|unilever|colgate-?palmolive|pepsico|coca-?cola)\b/i,
    /\b(?:wafer\s+starts|foundry|tsmc|asml|applied\s+materials|lam\s+research|\bkla\b|intel\s+corp|nvidia|micron)\b/i,
    // Aerospace MRO & Defense & Airlines
    /\b(?:ge\s+aerospace|safran|rolls-?royce|transdigm|heico|engine\s+flying\s+hours?|shop\s+visits?|ltsa\s+contract|lockheed\s+martin|available\s+seat\s+miles)\b/i,
    // Home Improvement / Self-Storage / OFS / Timber / Retail / Banks / SaaS
    /\b(?:home\s+depot|lowe'?s|comparable\s+store\s+sales|self-?storage|cold-?storage|revpaf|ffo\s+per\s+share|active\s+rig\s+days|contract\s+drilling|sawlog|pulpwood|timberland)\b/i,
    /\b(?:grocery|supermarket|restaurant|qsr\b|luxury|handbags?|auto\s+dealership|fleet\s+oec|cet1\b|naic\s+rbc|revpar\b|annual\s+recurring\s+revenue|\barr\b)\b/i,
  ];
  const explicitBannerIgas = EXPLICIT_IGAS_ISSUER_OR_TERM_RE.test(bannerLow);
  if (explicitBannerIgas) {
    const primaryNonIgas = /^\s*(?:valero|marathon|phillips\s+66|lyondellbasell|dow\s+inc|basf|exxonmobil|chevron|nextera|amcor|jacobs|procter|ge\s+aerospace|home\s+depot)/i.test(
      bannerLow,
    );
    return primaryNonIgas;
  }
  return NON_IGAS_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(entry: RawCellEntry, key: FieldKey, rowUsesPoints: boolean, expectedPct?: number): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;
  if (expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }
  if (key === "FCF_CONV_PCT" && entry.value > 0 && entry.value <= 2.5 && !rowUsesPoints) return entry.value * 100;
  const isGrowthKey =
    key === "VOL_GROWTH_PCT" ||
    key === "PRICE_MIX_PCT" ||
    key === "ENERGY_PT_PCT" ||
    key === "FX_MA_PCT" ||
    key === "REPORTED_GROWTH_PCT";
  if (isGrowthKey) {
    if (rowUsesPoints) return entry.value;
    // Only auto-scale unformatted growth decimals when the entire growth bridge is clearly decimal (not points!)
    return entry.value * 100;
  }
  if (rowUsesPoints && Math.abs(entry.value) >= 0.25) return entry.value;
  if (Math.abs(entry.value) <= 1.0) return entry.value * 100;
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  if (entry.hasInlineMult) return entry.value;
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function normalizeUnit(entry: RawCellEntry): number {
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
  periods: Array<{ seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; fields: Map<FieldKey, RawCellEntry> }>,
  sheetScale: number,
): Map<FieldKey, boolean> {
  const map = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "ONSITE_MIX_PCT",
    "VOL_GROWTH_PCT",
    "PRICE_MIX_PCT",
    "ENERGY_PT_PCT",
    "FX_MA_PCT",
    "REPORTED_GROWTH_PCT",
    "ENERGY_RAWMAT_PCT",
    "GROSS_MARGIN_PCT",
    "RD_INTENSITY_PCT",
    "OP_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "CAPEX_INTENSITY_PCT",
    "FCF_CONV_PCT",
    "ROC_PCT",
  ];
  const growthBridgeKeys: FieldKey[] = [
    "VOL_GROWTH_PCT",
    "PRICE_MIX_PCT",
    "ENERGY_PT_PCT",
    "FX_MA_PCT",
    "REPORTED_GROWTH_PCT",
  ];
  for (const pk of pctKeys) {
    if (growthBridgeKeys.includes(pk)) continue;
    let hasPoints = false;
    const thresh = pk === "FCF_CONV_PCT" ? 3.0 : 1.0;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) >= thresh) {
        hasPoints = true;
        break;
      }
    }
    map.set(pk, hasPoints);
  }

  // RT103-03: Unified growth-bridge scale detection (handles flat-year points [0.2, 0.15, 0.05 -> 0.40] AND decimal M&A spikes [0.02, 0.03, 0.55 -> 0.60]!).
  const gbVals: number[] = [];
  for (const pb of periods) {
    for (const gk of growthBridgeKeys) {
      const e = pb.fields.get(gk);
      if (e && !e.isPercentFmt && !e.fromPctString && Number.isFinite(e.value) && e.value !== 0) {
        gbVals.push(Math.abs(e.value));
      }
    }
  }
  let growthIsPoints = false;
  if (gbVals.length > 0) {
    const maxAbs = Math.max(...gbVals);
    if (maxAbs > 1.0) {
      growthIsPoints = true;
    } else {
      // Cross-check unformatted REPORTED_GROWTH_PCT against consecutive YoY TOTAL_REV when available
      let yoyDecVotes = 0;
      let yoyPtsVotes = 0;
      const fyPeriods = periods.filter((p) => p.seriesKey === "FY").sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < fyPeriods.length; i++) {
        const prev = fyPeriods[i - 1]!;
        const curr = fyPeriods[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        const pRevE = prev.fields.get("TOTAL_REV");
        const cRevE = curr.fields.get("TOTAL_REV");
        const gE = curr.fields.get("REPORTED_GROWTH_PCT");
        if (pRevE && cRevE && gE && !gE.isPercentFmt && !gE.fromPctString && gE.value !== 0) {
          const pRev = normalizeMoney(pRevE, sheetScale);
          const cRev = normalizeMoney(cRevE, sheetScale);
          if (pRev > 0 && cRev > 0) {
            const yoyPct = ((cRev - pRev) / pRev) * 100;
            const errPts = Math.abs(gE.value - yoyPct);
            const errDec = Math.abs(gE.value * 100 - yoyPct);
            if (errPts < errDec * 0.5) yoyPtsVotes++;
            else if (errDec < errPts * 0.5) yoyDecVotes++;
          }
        }
      }
      if (yoyPtsVotes > yoyDecVotes) {
        growthIsPoints = true;
      } else if (yoyDecVotes > yoyPtsVotes) {
        growthIsPoints = false;
      } else if (maxAbs <= 0.12) {
        growthIsPoints = false;
      } else {
        const smallDecCount = gbVals.filter((v) => v <= 0.05).length;
        growthIsPoints = smallDecCount * 2 < gbVals.length;
      }
    }
  }
  for (const gk of growthBridgeKeys) map.set(gk, growthIsPoints);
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
        if (/^\d{1,3}(?:\.\d{3})+,\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+,\d{1,2}%?$/.test(rawStr)) euHits++;
        if (/^\d{1,3}(?:,\d{3})+\.\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+\.\d{1,2}%?$/.test(rawStr)) usHits++;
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

    let bannerText = sheet.name;
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) bannerText += " " + cell.raw;
      }
    }
    const corpus = allTexts.join(" | ");
    if (isNonIndGasSheet(bannerText, corpus)) continue;

    const isEuLocale = euHits > usHits;
    const sheetScale = detectMoneyScaleFromText(bannerText) ?? 1;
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
      formulaErrors: [] as Array<{ label: string; raw: string; ref: IndGasAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let strongSignals = 0;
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
          /\b(?:plants?|facilities|asu|headcount|units?|volumes?)\b/i.test(label) && !detectCurrencyFromText(label);
        if (!isVolHeader) {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
          } else if (
            /\b(?:income\s+statement|profit\s*(?:&|and)\s*loss|balance\s+sheet|cash\s+flow|revenue\s+mix|growth\s+bridge|margin|capex|capital\s+allocation|backlog|debt|leverage|financial\s+summary)\b/i.test(
              label,
            )
          ) {
            // RT103-08: Reset section scale back to sheetScale on major section headers without an explicit scale!
            currentSectionScale = sheetScale;
          }
        }
        continue;
      }

      const cls = classifyIndGasRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: IndGasAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let hasInlineMult = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            hasInlineMult = Boolean(parsed.hasInlineMult);
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        if (negateIfPositive && val > 0) val = -val;
        ccy = ccy || detectCurrencyFromText(label);

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          ccy,
          rowScaleOverride,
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

    const hasExplicitTitle = EXPLICIT_IGAS_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectIndGasSubsector(bannerText, corpus),
      rowPctUsesPoints: buildRowPctPointsMap(periods, sheetScale),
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
  const bannerText = bannerParts.join("\n");
  const fullText = allParts.join("\n");
  if (!fullText || isNonIndGasSheet(bannerText, fullText)) return [];
  if (!EXPLICIT_IGAS_ISSUER_OR_TERM_RE.test(fullText)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: IndGasAuditRef }> }>();
  let strongSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const tblScale = detectMoneyScaleFromText(tblBanner) ?? moneyScale;
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyIndGasRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, tblScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(cls.key) && tblScale !== moneyScale ? tblScale : undefined);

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
        const ref: IndGasAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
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
        const existing = pb.fields.get(cls.key);
        const nextEntry: RawCellEntry = {
          value: rawVal,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: Boolean(parsed.hasInlineMult),
          ccy: parsed.ccy || detectCurrencyFromText(row.label),
          rowScaleOverride,
          rowIndex: ri + 1,
          rawText: cellText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({
              label: row.label,
              raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`,
              ref,
            });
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
  if (periods.length === 0 || strongSignals < 2) return [];

  return [
    {
      sheetName: "PDF_IndGas_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectIndGasSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods, moneyScale),
      periods,
    },
  ];
}

export function runIndustrialGasesSpecialtyMaterialsAudit(
  input: IndGasAuditInput,
  opts?: IndGasAuditOptions,
): IndGasAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "industrial_gases_schedule.xlsx";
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
        subsector: "GENERAL_SPECIALTY_MATERIALS",
        subsectorLabel: formatIndGasSubsectorLabel("GENERAL_SPECIALTY_MATERIALS"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: IndGasAuditCheck[] = [];
  const schedule: IndGasPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `IGAS-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    // RT103-09: Cap default tolerance at 0.5 reporting units (<= 0.5% of mag, min 1.0) so $30M plugs on $35B ALWAYS FAIL!
    return Math.max(Math.min(scale * 0.5, Math.abs(mag) * 0.005), 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const plantCountTol = (): number => (explicitMat === 0 ? 1e-6 : 0.5);

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const pushCheck = (chk: Omit<IndGasAuditCheck, "id" | "currency">) => {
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
      sched: IndGasPeriodSchedule;
      begBacklogRef?: IndGasAuditRef;
      endBacklogRef?: IndGasAuditRef;
      begPlantsRef?: IndGasAuditRef;
      endPlantsRef?: IndGasAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): IndGasAuditRef[] => {
        const out: IndGasAuditRef[] = [];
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
      const getU = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeUnit(e) : undefined;
      };
      const getP = (k: FieldKey, expPct?: number): number | undefined => {
        const e = f.get(k);
        return e ? normalizePct(e, k, tbl.rowPctUsesPoints.get(k) ?? false, expPct) : undefined;
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "IGAS_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent ROC & Leverage proofs.`);
      }

      const onsiteRevenue = getM("ONSITE_REV");
      const merchantRevenue = getM("MERCHANT_REV");
      const packagedRevenue = getM("PACKAGED_REV");
      const totalRevenue = getM("TOTAL_REV");

      const begBacklog = getM("BEG_BACKLOG");
      const projectSignings = getM("PROJECT_SIGNINGS");
      const projectStartups = getM("PROJECT_STARTUPS");
      const backlogFxAdj = getM("BACKLOG_FX_ADJ");
      const endBacklog = getM("END_BACKLOG");

      const begPlants = getU("BEG_PLANTS");
      const plantsStarted = getU("PLANTS_STARTED");
      const plantsRetired = getU("PLANTS_RETIRED");
      const endPlants = getU("END_PLANTS");

      const energyPassThroughRev = getM("ENERGY_PT_REV");
      const baseRevenueExPassThrough = getM("BASE_REV_EX_PT");
      const energyRawMatCost = getM("ENERGY_RAWMAT_COST");

      const cogs = getM("COGS");
      const grossProfit = getM("GROSS_PROFIT");
      const rdExpense = getM("RD_EXPENSE");
      const sgaExpense = getM("SGA_EXPENSE");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");

      const growthCapex = getM("GROWTH_CAPEX");
      const maintenanceCapex = getM("MAINT_CAPEX");
      const totalCapex = getM("TOTAL_CAPEX");
      const operatingCashFlow = getM("CFO");
      const freeCashFlow = getM("FCF");
      const nopat = getM("NOPAT");
      const investedCapital = getM("INVESTED_CAPITAL");
      const cashDividends = getM("CASH_DIVIDENDS");
      const dividendCoverage = getU("DIVIDEND_COV");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getU("NET_DEBT_EBITDA");

      // Strict non-negative domain guards (retirements/startups/dividends may be reported negative e.g. (50) or positive 50!)
      const nonNegPairs: Array<[FieldKey, string, number | undefined, IndGasAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["ONSITE_REV", "On-Site / Tonnage Revenue", onsiteRevenue, "MONEY"],
        ["MERCHANT_REV", "Merchant Liquid Revenue", merchantRevenue, "MONEY"],
        ["PACKAGED_REV", "Packaged / Cylinder Revenue", packagedRevenue, "MONEY"],
        ["BEG_BACKLOG", "Beginning Sale-of-Gas Backlog", begBacklog, "MONEY"],
        ["PROJECT_SIGNINGS", "New Project Signings", projectSignings, "MONEY"],
        ["END_BACKLOG", "Ending Sale-of-Gas Backlog", endBacklog, "MONEY"],
        ["BEG_PLANTS", "Beginning On-Site Plants", begPlants, "COUNT"],
        ["PLANTS_STARTED", "On-Site Plant Start-Ups", plantsStarted, "COUNT"],
        ["END_PLANTS", "Ending On-Site Plants", endPlants, "COUNT"],
        ["ENERGY_RAWMAT_COST", "Energy & Raw Material Cost", energyRawMatCost, "MONEY"],
        ["CASH", "Cash & Cash Equivalents", cashAndEquivalents, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "IGAS_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            unit,
            refs: refsOf(k),
          });
        }
      }

      // Disambiguate percentages
      const expOnsiteMix = onsiteRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (onsiteRevenue / totalRevenue) * 100 : undefined;
      const onsiteMixPct = getP("ONSITE_MIX_PCT", expOnsiteMix);

      const volumeGrowthPct = getP("VOL_GROWTH_PCT");
      const priceMixGrowthPct = getP("PRICE_MIX_PCT");
      const energyPassThroughPct = getP("ENERGY_PT_PCT");
      const fxMaGrowthPct = getP("FX_MA_PCT");
      const growthPartsCount = [volumeGrowthPct, priceMixGrowthPct, energyPassThroughPct, fxMaGrowthPct].filter((x) => x !== undefined).length;
      const expGrowth =
        growthPartsCount >= 2
          ? (volumeGrowthPct ?? 0) + (priceMixGrowthPct ?? 0) + (energyPassThroughPct ?? 0) + (fxMaGrowthPct ?? 0)
          : undefined;
      const reportedGrowthPct = getP("REPORTED_GROWTH_PCT", expGrowth);

      const expEnergyRmPct = energyRawMatCost !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(energyRawMatCost) / totalRevenue) * 100 : undefined;
      const energyRawMatPct = getP("ENERGY_RAWMAT_PCT", expEnergyRmPct);
      const expGmPct = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGmPct);
      const expRdPct = rdExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(rdExpense) / totalRevenue) * 100 : undefined;
      const rdIntensityPct = getP("RD_INTENSITY_PCT", expRdPct);
      const expOpMargin = operatingIncome !== undefined && totalRevenue && totalRevenue > 0 ? (operatingIncome / totalRevenue) * 100 : undefined;
      const operatingMarginPct = getP("OP_MARGIN_PCT", expOpMargin);
      const expEbitdaMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbitdaMargin);
      const expCapexInt = totalCapex !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(totalCapex) / totalRevenue) * 100 : undefined;
      const capexIntensityPct = getP("CAPEX_INTENSITY_PCT", expCapexInt);
      const expFcfConvEb = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const expFcfConvCfo = freeCashFlow !== undefined && operatingCashFlow && operatingCashFlow > 0 ? (freeCashFlow / operatingCashFlow) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConvEb ?? expFcfConvCfo);

      const prevPeriod = periodSchedulesForTable.find((p) => p.seriesKey === pb.seriesKey && p.seqStep === pb.seqStep - 1);
      const avgIc = investedCapital !== undefined && prevPeriod?.sched.investedCapital !== undefined ? (prevPeriod.sched.investedCapital + investedCapital) / 2 : undefined;
      const expRocEnd = pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 ? ((nopat * pb.ann) / investedCapital) * 100 : undefined;
      const expRocAvg = pb.ann > 0 && nopat !== undefined && avgIc && avgIc > 0 ? ((nopat * pb.ann) / avgIc) * 100 : undefined;
      const rocPct = getP("ROC_PCT", expRocEnd ?? expRocAvg);

      // Percentage range domain guards
      if (onsiteMixPct !== undefined && (onsiteMixPct < 0 || onsiteMixPct > 100)) {
        pushCheck({
          kind: "IGAS_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Out-of-Range On-Site Mix %`,
          detail: `On-Site Mix % must lie in [0%, 100%] (reported ${fmtNum(onsiteMixPct, 2)}%).`,
          expectedValue: onsiteMixPct < 0 ? 0 : 100,
          actualValue: onsiteMixPct,
          variance: onsiteMixPct - (onsiteMixPct < 0 ? 0 : 100),
          unit: "PCT",
          refs: refsOf("ONSITE_MIX_PCT"),
        });
      }
      if (grossMarginPct !== undefined && grossMarginPct > 100) {
        pushCheck({
          kind: "IGAS_DOMAIN_PROOF",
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
      // RT103-07: Complete domain guards for Energy/RawMat %, R&D Intensity %, and CapEx Intensity %
      const pctRangeGuards: Array<[FieldKey, string, number | undefined]> = [
        ["ENERGY_RAWMAT_PCT", "Energy & Raw Material Cost % of Revenue", energyRawMatPct],
        ["RD_INTENSITY_PCT", "R&D Intensity % of Revenue", rdIntensityPct],
        ["CAPEX_INTENSITY_PCT", "CapEx Intensity % of Revenue", capexIntensityPct],
      ];
      for (const [k, nm, v] of pctRangeGuards) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "IGAS_DOMAIN_PROOF",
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

      // 1. IGAS_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["ONSITE_REV", "MERCHANT_REV", "PACKAGED_REV"];
      const distinctRevBuckets = revKeys.filter((k) => f.has(k)).length;
      if (totalRevenue !== undefined && distinctRevBuckets >= 2) {
        const expRev = (onsiteRevenue ?? 0) + (merchantRevenue ?? 0) + (packagedRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Industrial Gas / Specialty Revenue Mix Cross-Foot`,
          detail: ok
            ? `Segment revenues sum to ${formatIndGasMoney(expRev, ccy)}, tying Total Revenue ${formatIndGasMoney(totalRevenue, ccy)}.`
            : `Segment revenues sum to ${formatIndGasMoney(expRev, ccy)} vs Total Revenue ${formatIndGasMoney(totalRevenue, ccy)} (variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("ONSITE_REV", "MERCHANT_REV", "PACKAGED_REV", "TOTAL_REV"),
        });
      }
      if (onsiteRevenue !== undefined && totalRevenue && totalRevenue > 0 && onsiteMixPct !== undefined) {
        const expOm = (onsiteRevenue / totalRevenue) * 100;
        const diff = onsiteMixPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: On-Site / Take-or-Pay Revenue Mix % Proof`,
          detail: ok
            ? `On-Site Mix ${fmtNum(onsiteMixPct, 1)}% matches On-Site Revenue ÷ Total Revenue (${fmtNum(expOm, 1)}%).`
            : `Reported On-Site Mix ${fmtNum(onsiteMixPct, 1)}% differs from implied ${fmtNum(expOm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: onsiteMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ONSITE_REV", "TOTAL_REV", "ONSITE_MIX_PCT"),
        });
      }

      // 2. IGAS_GROWTH_BRIDGE_PROOF
      if (expGrowth !== undefined && reportedGrowthPct !== undefined) {
        const diff = reportedGrowthPct - expGrowth;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_GROWTH_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Revenue Growth Bridge (Volume + Price/Mix + Pass-Through + FX)`,
          detail: ok
            ? `Reported Growth ${fmtNum(reportedGrowthPct, 2)}% ties to Volume + Price/Mix + Pass-Through + FX (${fmtNum(expGrowth, 2)}%).`
            : `Reported Growth ${fmtNum(reportedGrowthPct, 2)}% differs from bridge sum ${fmtNum(expGrowth, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGrowth,
          actualValue: reportedGrowthPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("VOL_GROWTH_PCT", "PRICE_MIX_PCT", "ENERGY_PT_PCT", "FX_MA_PCT", "REPORTED_GROWTH_PCT"),
        });
      }

      // 3. IGAS_BACKLOG_ROLLFORWARD_PROOF
      if (begBacklog !== undefined && endBacklog !== undefined && (projectSignings !== undefined || projectStartups !== undefined)) {
        const expEndBl = begBacklog + (projectSignings ?? 0) - Math.abs(projectStartups ?? 0) + (backlogFxAdj ?? 0);
        const diff = endBacklog - expEndBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expEndBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_BACKLOG_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Sale-of-Gas Project Backlog Rollforward`,
          detail: ok
            ? `Ending Backlog ${formatIndGasMoney(endBacklog, ccy)} ties to Beg + Signings − Start-Ups${backlogFxAdj ? " + FX/Adj" : ""} (${formatIndGasMoney(expEndBl, ccy)}).`
            : `Reported Ending Backlog ${formatIndGasMoney(endBacklog, ccy)} differs from rollforward ${formatIndGasMoney(expEndBl, ccy)} (variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expEndBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "PROJECT_SIGNINGS", "PROJECT_STARTUPS", "BACKLOG_FX_ADJ", "END_BACKLOG"),
        });
      }

      // 5. IGAS_PLANT_ROLLFORWARD_PROOF
      if (begPlants !== undefined && endPlants !== undefined && (plantsStarted !== undefined || plantsRetired !== undefined)) {
        const expEndPl = begPlants + (plantsStarted ?? 0) - Math.abs(plantsRetired ?? 0);
        const diff = endPlants - expEndPl;
        const ok = Math.abs(diff) <= plantCountTol();
        pushCheck({
          kind: "IGAS_PLANT_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: On-Site / ASU Plant Count Rollforward`,
          detail: ok
            ? `Beg Plants (${fmtNum(begPlants, 0)}) + Start-Ups (${fmtNum(plantsStarted ?? 0, 0)}) − Retired (${fmtNum(Math.abs(plantsRetired ?? 0), 0)}) = Ending (${fmtNum(endPlants, 0)}).`
            : `Implied Ending Plants (${fmtNum(expEndPl, 0)}) differs from reported (${fmtNum(endPlants, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expEndPl,
          actualValue: endPlants,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_PLANTS", "PLANTS_STARTED", "PLANTS_RETIRED", "END_PLANTS"),
        });
      }

      // 7. IGAS_ENERGY_PASSTHROUGH_PROOF
      if (totalRevenue !== undefined && energyPassThroughRev !== undefined && baseRevenueExPassThrough !== undefined) {
        const expBase = totalRevenue - energyPassThroughRev;
        const diff = baseRevenueExPassThrough - expBase;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(baseRevenueExPassThrough), Math.abs(expBase)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_ENERGY_PASSTHROUGH_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Base Revenue ex-Energy Pass-Through Cross-Foot`,
          detail: ok
            ? `Base Revenue ex-Pass-Through ${formatIndGasMoney(baseRevenueExPassThrough, ccy)} ties to Total Revenue − Energy Pass-Through (${formatIndGasMoney(expBase, ccy)}).`
            : `Reported Base Revenue ${formatIndGasMoney(baseRevenueExPassThrough, ccy)} differs from implied ${formatIndGasMoney(expBase, ccy)} (variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expBase,
          actualValue: baseRevenueExPassThrough,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "ENERGY_PT_REV", "BASE_REV_EX_PT"),
        });
      }
      if (energyRawMatCost !== undefined && totalRevenue && totalRevenue > 0 && energyRawMatPct !== undefined) {
        const expErm = (Math.abs(energyRawMatCost) / totalRevenue) * 100;
        const diff = energyRawMatPct - expErm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_ENERGY_PASSTHROUGH_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Energy & Raw Material Cost % of Revenue Proof`,
          detail: ok
            ? `Energy/RawMat Cost ${fmtNum(energyRawMatPct, 2)}% ties to Energy/RawMat Cost ÷ Revenue (${fmtNum(expErm, 2)}%).`
            : `Reported Energy/RawMat % ${fmtNum(energyRawMatPct, 2)}% differs from implied ${fmtNum(expErm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expErm,
          actualValue: energyRawMatPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ENERGY_RAWMAT_COST", "TOTAL_REV", "ENERGY_RAWMAT_PCT"),
        });
      }

      // 8. IGAS_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(cogs);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot (Revenue − COGS)`,
          detail: ok
            ? `Gross Profit ${formatIndGasMoney(grossProfit, ccy)} ties to Revenue − Cost of Sales (${formatIndGasMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatIndGasMoney(grossProfit, ccy)} differs from implied ${formatIndGasMoney(expGp, ccy)} (variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COGS", "GROSS_PROFIT"),
        });
      }
      if (grossProfit !== undefined && totalRevenue && totalRevenue > 0 && grossMarginPct !== undefined) {
        const expGm = (grossProfit / totalRevenue) * 100;
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Revenue (${fmtNum(expGm, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expGm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // 9. IGAS_OP_PROFIT_PROOF
      if (grossProfit !== undefined && sgaExpense !== undefined && operatingIncome !== undefined) {
        // RT103-07: Reject mixed opposite signs on R&D vs SG&A (e.g., positive credit + negative expense) rather than masking via Math.abs!
        const mixedOpexSign = rdExpense !== undefined && rdExpense !== 0 && sgaExpense !== 0 && Math.sign(rdExpense) !== Math.sign(sgaExpense);
        const rdDed = rdExpense !== undefined ? Math.abs(rdExpense) : 0;
        const expEbit = grossProfit - rdDed - Math.abs(sgaExpense);
        const diff = operatingIncome - expEbit;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(operatingIncome), Math.abs(expEbit)));
        const ok = !mixedOpexSign && Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_OP_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: mixedOpexSign
            ? `${pb.period}: Conflicting Sign Convention in R&D vs SG&A`
            : `${pb.period}: Operating Income (EBIT) Bridge`,
          detail: mixedOpexSign
            ? `R&D (${formatIndGasMoney(rdExpense!, ccy)}) and SG&A (${formatIndGasMoney(sgaExpense, ccy)}) carry opposite signs; expense rows must follow a consistent sign convention.`
            : ok
              ? `Operating Income ${formatIndGasMoney(operatingIncome, ccy)} ties to Gross Profit − ${rdDed > 0 ? "R&D − " : ""}SG&A (${formatIndGasMoney(expEbit, ccy)}).`
              : `Reported Operating Income ${formatIndGasMoney(operatingIncome, ccy)} differs from bridge ${formatIndGasMoney(expEbit, ccy)} (variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expEbit,
          actualValue: operatingIncome,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("GROSS_PROFIT", "RD_EXPENSE", "SGA_EXPENSE", "OP_INCOME"),
        });
      }
      if (rdExpense !== undefined && totalRevenue && totalRevenue > 0 && rdIntensityPct !== undefined) {
        const expRdi = (Math.abs(rdExpense) / totalRevenue) * 100;
        const diff = rdIntensityPct - expRdi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_OP_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: R&D Intensity % of Revenue Proof`,
          detail: ok
            ? `R&D Intensity ${fmtNum(rdIntensityPct, 2)}% matches R&D ÷ Revenue (${fmtNum(expRdi, 2)}%).`
            : `Reported R&D Intensity ${fmtNum(rdIntensityPct, 2)}% differs from implied ${fmtNum(expRdi, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expRdi,
          actualValue: rdIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("RD_EXPENSE", "TOTAL_REV", "RD_INTENSITY_PCT"),
        });
      }
      if (operatingIncome !== undefined && totalRevenue && totalRevenue > 0 && operatingMarginPct !== undefined) {
        const expOm = (operatingIncome / totalRevenue) * 100;
        const diff = operatingMarginPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_OP_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating (EBIT) Margin % Proof`,
          detail: ok
            ? `Operating Margin ${fmtNum(operatingMarginPct, 2)}% matches EBIT ÷ Revenue (${fmtNum(expOm, 2)}%).`
            : `Reported Operating Margin ${fmtNum(operatingMarginPct, 2)}% differs from implied ${fmtNum(expOm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: operatingMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OP_INCOME", "TOTAL_REV", "OP_MARGIN_PCT"),
        });
      }

      // 10. IGAS_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || ebitdaAdjustments !== undefined)) {
        const expEb = operatingIncome + Math.abs(depreciationAmort ?? 0) + (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `Adjusted EBITDA ${formatIndGasMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitdaAdjustments ? " + Adj" : ""} (${formatIndGasMoney(expEb, ccy)}).`
            : `Reported Adjusted EBITDA ${formatIndGasMoney(adjEbitda, ccy)} differs from bridge ${formatIndGasMoney(expEb, ccy)} (variance ${formatIndGasMoney(diff, ccy)}).`,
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
          kind: "IGAS_EBITDA_BRIDGE_PROOF",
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

      // 11. IGAS_CAPEX_SPLIT_PROOF
      if (growthCapex !== undefined && maintenanceCapex !== undefined && totalCapex !== undefined) {
        // RT103-07: Reject mixed opposite signs on Growth vs Maintenance CapEx (e.g., -3,000 and +1,500) rather than summing Math.abs!
        const mixedCapexSign = growthCapex !== 0 && maintenanceCapex !== 0 && Math.sign(growthCapex) !== Math.sign(maintenanceCapex);
        const expCapex = Math.abs(growthCapex) + Math.abs(maintenanceCapex);
        const diff = Math.abs(totalCapex) - expCapex;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalCapex), expCapex));
        const ok = !mixedCapexSign && Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: mixedCapexSign
            ? `${pb.period}: Conflicting Sign Convention in Growth vs Maintenance CapEx`
            : `${pb.period}: CapEx Split Cross-Foot (Growth/Backlog + Maintenance)`,
          detail: mixedCapexSign
            ? `Growth/Backlog CapEx (${formatIndGasMoney(growthCapex, ccy)}) and Maintenance CapEx (${formatIndGasMoney(maintenanceCapex, ccy)}) carry opposite signs; CapEx split rows must follow a consistent sign convention.`
            : ok
              ? `Total CapEx ${formatIndGasMoney(Math.abs(totalCapex), ccy)} ties to Growth + Maintenance CapEx (${formatIndGasMoney(expCapex, ccy)}).`
              : `Reported Total CapEx ${formatIndGasMoney(Math.abs(totalCapex), ccy)} differs from sum ${formatIndGasMoney(expCapex, ccy)} (variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expCapex,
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
          kind: "IGAS_CAPEX_SPLIT_PROOF",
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

      // 12. IGAS_FCF_CONV_PROOF
      if (operatingCashFlow !== undefined && totalCapex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(totalCapex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − Total CapEx) Cross-Foot`,
          detail: ok
            ? `Free Cash Flow ${formatIndGasMoney(freeCashFlow, ccy)} ties to CFO − Total CapEx (${formatIndGasMoney(expFcf, ccy)}).`
            : `Reported FCF ${formatIndGasMoney(freeCashFlow, ccy)} differs from CFO − CapEx (${formatIndGasMoney(expFcf, ccy)}, variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "TOTAL_CAPEX", "FCF"),
        });
      }
      if (freeCashFlow !== undefined && fcfConversionPct !== undefined && (expFcfConvEb !== undefined || expFcfConvCfo !== undefined)) {
        const chosenFcfExp =
          expFcfConvEb !== undefined && expFcfConvCfo !== undefined
            ? Math.abs(fcfConversionPct - expFcfConvEb) <= Math.abs(fcfConversionPct - expFcfConvCfo)
              ? expFcfConvEb
              : expFcfConvCfo
            : (expFcfConvEb ?? expFcfConvCfo)!;
        const basisLabel = chosenFcfExp === expFcfConvEb ? "Adj. EBITDA" : "Operating Cash Flow";
        const diff = fcfConversionPct - chosenFcfExp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF Conversion % (FCF ÷ ${basisLabel}) Proof`,
          detail: ok
            ? `FCF Conversion ${fmtNum(fcfConversionPct, 1)}% matches FCF ÷ ${basisLabel} (${fmtNum(chosenFcfExp, 1)}%).`
            : `Reported FCF Conversion ${fmtNum(fcfConversionPct, 1)}% differs from implied ${fmtNum(chosenFcfExp, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenFcfExp,
          actualValue: fcfConversionPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", "ADJ_EBITDA", "CFO", "FCF_CONV_PCT"),
        });
      }

      // 13. IGAS_ROC_ROIC_PROOF
      if (pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 && rocPct !== undefined) {
        const chosenRoc =
          expRocAvg !== undefined && expRocEnd !== undefined && Math.abs(rocPct - expRocAvg) < Math.abs(rocPct - expRocEnd)
            ? expRocAvg
            : expRocEnd!;
        const diff = rocPct - chosenRoc;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "IGAS_ROC_ROIC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Return on Capital (ROC / ROIC) Proof`,
          detail: ok
            ? `ROC ${fmtNum(rocPct, 2)}% matches Annualized NOPAT ÷ Capital Employed (${fmtNum(chosenRoc, 2)}%).`
            : `Reported ROC ${fmtNum(rocPct, 2)}% differs from implied ${fmtNum(chosenRoc, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenRoc,
          actualValue: rocPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("NOPAT", "INVESTED_CAPITAL", "ROC_PCT"),
        });
      }

      // 14. IGAS_DIVIDEND_COVERAGE_PROOF
      if (cashDividends !== undefined && cashDividends === 0 && dividendCoverage !== undefined) {
        // RT103-07: Fail divide-by-zero when Cash Dividends = 0 yet a finite Dividend Coverage ratio is reported!
        pushCheck({
          kind: "IGAS_DIVIDEND_COVERAGE_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Invalid Dividend Coverage with Zero Cash Dividends`,
          detail: `Reported Dividend Coverage ${fmtNum(dividendCoverage, 2)}× is undefined when Cash Dividends Paid is zero.`,
          actualValue: dividendCoverage,
          unit: "RATIO",
          refs: refsOf("CASH_DIVIDENDS", "DIVIDEND_COV"),
        });
      }
      if (freeCashFlow !== undefined && cashDividends !== undefined && Math.abs(cashDividends) > 0 && dividendCoverage !== undefined) {
        const expDc = freeCashFlow / Math.abs(cashDividends);
        const diff = dividendCoverage - expDc;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "IGAS_DIVIDEND_COVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF Dividend Coverage (FCF ÷ Cash Dividends) Proof`,
          detail: ok
            ? `Dividend Coverage ${fmtNum(dividendCoverage, 2)}× matches FCF ÷ Cash Dividends (${fmtNum(expDc, 2)}×).`
            : `Reported Dividend Coverage ${fmtNum(dividendCoverage, 2)}× differs from implied ${fmtNum(expDc, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expDc,
          actualValue: dividendCoverage,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("FCF", "CASH_DIVIDENDS", "DIVIDEND_COV"),
        });
      }

      // 15. IGAS_NET_DEBT_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "IGAS_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot (Total Debt − Cash)`,
          detail: ok
            ? `Net Debt ${formatIndGasMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatIndGasMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatIndGasMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatIndGasMoney(expNd, ccy)}, variance ${formatIndGasMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }

      // 16. IGAS_LEVERAGE_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt > 0 && netDebtToEbitda !== undefined && netDebtToEbitda >= 0) {
        pushCheck({
          kind: "IGAS_LEVERAGE_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Positive Net Leverage with Non-Positive Adj. EBITDA`,
          detail: `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× is invalid when Net Debt is positive (${formatIndGasMoney(effNetDebt, ccy)}) and Adj. EBITDA is non-positive.`,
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
          kind: "IGAS_LEVERAGE_PROOF",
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

      // ── 5 Peer-Tiered AMBER Watches ──
      if (priceMixGrowthPct !== undefined && priceMixGrowthPct < 0.0) {
        pushCheck({
          kind: "IGAS_WATCH_PRICING",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative Price / Mix Realization (< 0.0%)`,
          detail: `Price/Mix Growth ${fmtNum(priceMixGrowthPct, 2)}% is negative — monitor merchant gas/coatings pricing discipline and take-or-pay escalators.`,
          expectedValue: 0.0,
          actualValue: priceMixGrowthPct,
          variance: priceMixGrowthPct,
          unit: "PCT",
          refs: refsOf("PRICE_MIX_PCT"),
        });
      }

      const effEbMargin = adjEbitdaMarginPct ?? expEbitdaMargin;
      const ebFloor =
        tbl.subsector === "INDUSTRIAL_GASES_ONSITE"
          ? 28.0
          : tbl.subsector === "SPECIALTY_COATINGS_ADHESIVES"
            ? 16.0
            : 20.0;
      if (effEbMargin !== undefined && effEbMargin < ebFloor) {
        pushCheck({
          kind: "IGAS_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITDA Margin Compression (< ${ebFloor.toFixed(0)}%)`,
          detail: `Adj. EBITDA Margin ${fmtNum(effEbMargin, 1)}% is below the ${ebFloor.toFixed(0)}% ${formatIndGasSubsectorLabel(tbl.subsector)} benchmark.`,
          expectedValue: ebFloor,
          actualValue: effEbMargin,
          variance: effEbMargin - ebFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }

      const effCapexInt = capexIntensityPct ?? expCapexInt;
      const capexCeiling = tbl.subsector === "INDUSTRIAL_GASES_ONSITE" ? 22.0 : 7.0;
      if (effCapexInt !== undefined && effCapexInt > capexCeiling) {
        pushCheck({
          kind: "IGAS_WATCH_CAPEX_INTENSITY",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated CapEx Intensity (> ${capexCeiling.toFixed(0)}% of Revenue)`,
          detail: `CapEx Intensity ${fmtNum(effCapexInt, 1)}% exceeds the ${capexCeiling.toFixed(0)}% ${formatIndGasSubsectorLabel(tbl.subsector)} threshold — verify mega-project returns and FCF self-funding.`,
          expectedValue: capexCeiling,
          actualValue: effCapexInt,
          variance: effCapexInt - capexCeiling,
          unit: "PCT",
          refs: refsOf("CAPEX_INTENSITY_PCT", "TOTAL_CAPEX", "TOTAL_REV"),
        });
      }

      const effRoc = rocPct ?? expRocEnd ?? expRocAvg;
      const rocFloor = tbl.subsector === "SPECIALTY_COATINGS_ADHESIVES" ? 10.0 : 12.0;
      if (effRoc !== undefined && effRoc < rocFloor) {
        pushCheck({
          kind: "IGAS_WATCH_ROC",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Return on Capital Below Hurdle (< ${rocFloor.toFixed(0)}%)`,
          detail: `ROC / ROIC ${fmtNum(effRoc, 1)}% is below the ${rocFloor.toFixed(0)}% institutional capital-return hurdle.`,
          expectedValue: rocFloor,
          actualValue: effRoc,
          variance: effRoc - rocFloor,
          unit: "PCT",
          refs: refsOf("ROC_PCT", "NOPAT", "INVESTED_CAPITAL"),
        });
      }

      const effLev =
        netDebtToEbitda ??
        (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCap = tbl.subsector === "INDUSTRIAL_GASES_ONSITE" ? 3.0 : 3.5;
      if ((effLev !== undefined && effLev > levCap) || (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0)) {
        pushCheck({
          kind: "IGAS_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Net Leverage (> ${levCap.toFixed(1)}×)`,
          detail:
            effLev !== undefined
              ? `Net Debt / Adj. EBITDA ${fmtNum(effLev, 2)}× exceeds the ${levCap.toFixed(1)}× ${formatIndGasSubsectorLabel(tbl.subsector)} watch ceiling.`
              : `Positive Net Debt (${formatIndGasMoney(effNetDebt!, ccy)}) with non-positive Adj. EBITDA.`,
          expectedValue: levCap,
          actualValue: effLev,
          variance: effLev !== undefined ? effLev - levCap : undefined,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      const effDivCov =
        dividendCoverage ?? (freeCashFlow !== undefined && cashDividends && Math.abs(cashDividends) > 0 ? freeCashFlow / Math.abs(cashDividends) : undefined);
      const sched: IndGasPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        onsiteRevenue,
        merchantRevenue,
        packagedRevenue,
        totalRevenue,
        onsiteMixPct: onsiteMixPct ?? expOnsiteMix,
        volumeGrowthPct,
        priceMixGrowthPct,
        energyPassThroughPct,
        fxMaGrowthPct,
        reportedGrowthPct,
        begBacklog,
        projectSignings,
        projectStartups,
        backlogFxAdj,
        endBacklog,
        begPlants,
        plantsStarted,
        plantsRetired,
        endPlants,
        energyPassThroughRev,
        baseRevenueExPassThrough,
        energyRawMatCost,
        energyRawMatPct: energyRawMatPct ?? expEnergyRmPct,
        cogs,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGmPct,
        rdExpense,
        rdIntensityPct: rdIntensityPct ?? expRdPct,
        sgaExpense,
        operatingIncome,
        operatingMarginPct: operatingMarginPct ?? expOpMargin,
        depreciationAmort,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: effEbMargin,
        growthCapex,
        maintenanceCapex,
        totalCapex,
        capexIntensityPct: effCapexInt,
        operatingCashFlow,
        freeCashFlow,
        fcfConversionPct: fcfConversionPct ?? expFcfConvEb ?? expFcfConvCfo,
        nopat,
        investedCapital,
        rocPct: effRoc,
        cashDividends,
        dividendCoverage: effDivCov,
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
        begBacklogRef: f.get("BEG_BACKLOG")?.ref,
        endBacklogRef: f.get("END_BACKLOG")?.ref,
        begPlantsRef: f.get("BEG_PLANTS")?.ref,
        endPlantsRef: f.get("END_PLANTS")?.ref,
      });
    }

    // 4 & 6: Strict consecutive series-grouped Carryforwards (FY/Q/H only)
    for (const sk of ["FY", "Q", "H"] as const) {
      const group = periodSchedulesForTable.filter((p) => p.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < group.length; i++) {
        const prev = group[i - 1]!;
        const curr = group[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.sched.endBacklog !== undefined && curr.sched.begBacklog !== undefined) {
          const diff = curr.sched.begBacklog - prev.sched.endBacklog;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.sched.begBacklog), Math.abs(prev.sched.endBacklog)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "IGAS_BACKLOG_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Sale-of-Gas Backlog Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Backlog (${formatIndGasMoney(curr.sched.begBacklog, ccy)}) matches ${prev.sched.period} Ending Backlog (${formatIndGasMoney(prev.sched.endBacklog, ccy)}).`
              : `${curr.sched.period} Beginning Backlog (${formatIndGasMoney(curr.sched.begBacklog, ccy)}) breaks from ${prev.sched.period} Ending (${formatIndGasMoney(prev.sched.endBacklog, ccy)}, variance ${formatIndGasMoney(diff, ccy)}).`,
            expectedValue: prev.sched.endBacklog,
            actualValue: curr.sched.begBacklog,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endBacklogRef, curr.begBacklogRef].filter((r): r is IndGasAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endPlants !== undefined && curr.sched.begPlants !== undefined) {
          const diff = curr.sched.begPlants - prev.sched.endPlants;
          const ok = Math.abs(diff) <= plantCountTol();
          pushCheck({
            kind: "IGAS_PLANT_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: On-Site Plant Count Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Plants (${fmtNum(curr.sched.begPlants, 0)}) matches ${prev.sched.period} Ending Plants (${fmtNum(prev.sched.endPlants, 0)}).`
              : `${curr.sched.period} Beginning Plants (${fmtNum(curr.sched.begPlants, 0)}) breaks from ${prev.sched.period} Ending (${fmtNum(prev.sched.endPlants, 0)}, variance ${fmtNum(diff, 1)}).`,
            expectedValue: prev.sched.endPlants,
            actualValue: curr.sched.begPlants,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endPlantsRef, curr.begPlantsRef].filter((r): r is IndGasAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: IndGasAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  const primarySheet = latestEntry?.sheetName;
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;
  // RT103-06: Scope headline metrics strictly to primarySheet so Sheet 1 USD metrics are NEVER grafted onto Sheet 2 EUR headlines!
  const latestVal = <K extends keyof IndGasPeriodSchedule>(k: K): IndGasPeriodSchedule[K] | undefined => {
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
      subsectorLabel: formatIndGasSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue"),
      latestOnsiteMixPct: latestVal("onsiteMixPct"),
      latestPriceMixGrowthPct: latestVal("priceMixGrowthPct"),
      latestEndBacklog: latestVal("endBacklog"),
      latestEndPlants: latestVal("endPlants"),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestOperatingMarginPct: latestVal("operatingMarginPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestCapexIntensityPct: latestVal("capexIntensityPct"),
      latestFreeCashFlow: latestVal("freeCashFlow"),
      latestFcfConversionPct: latestVal("fcfConversionPct"),
      latestRocPct: latestVal("rocPct"),
      latestDividendCoverage: latestVal("dividendCoverage"),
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
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/`/g, "\\`")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

export function renderIndustrialGasesAuditMarkdown(report: IndGasAuditReport, meta?: EngagementMetadata): string {
  const ccy = report.metrics.currency;
  const lines: string[] = [
    `# Crossfoot Industrial Gases, Specialty Coatings, Adhesives & Electronic Materials Audit Memo`,
    ``,
    `- **Source:** \`${mdCell(report.sourceName)}\``,
  ];
  if (meta?.clientName) lines.push(`- **Client / Target:** ${mdCell(meta.clientName)}`);
  if (meta?.engagementPeriod) lines.push(`- **Engagement Period:** ${mdCell(meta.engagementPeriod)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${mdCell(meta.reviewer)}`);
  lines.push(
    `- **Subsector:** ${mdCell(report.metrics.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail across ${report.metrics.periodCount} periods)`,
    ``,
    `## Key Headline Metrics`,
  );
  if (report.metrics.latestTotalRevenue !== undefined) lines.push(`- **Total Revenue:** ${formatIndGasMoney(report.metrics.latestTotalRevenue, ccy)}`);
  if (report.metrics.latestOnsiteMixPct !== undefined) lines.push(`- **On-Site / Take-or-Pay Mix:** ${report.metrics.latestOnsiteMixPct.toFixed(1)}%`);
  if (report.metrics.latestPriceMixGrowthPct !== undefined) lines.push(`- **Price / Mix Growth:** ${report.metrics.latestPriceMixGrowthPct.toFixed(2)}%`);
  if (report.metrics.latestEndBacklog !== undefined) lines.push(`- **Sale-of-Gas Backlog:** ${formatIndGasMoney(report.metrics.latestEndBacklog, ccy)}`);
  if (report.metrics.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adj. EBITDA Margin:** ${report.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
  if (report.metrics.latestCapexIntensityPct !== undefined) lines.push(`- **CapEx Intensity:** ${report.metrics.latestCapexIntensityPct.toFixed(1)}%`);
  if (report.metrics.latestRocPct !== undefined) lines.push(`- **Return on Capital (ROC):** ${report.metrics.latestRocPct.toFixed(1)}%`);
  if (report.metrics.latestDividendCoverage !== undefined) lines.push(`- **FCF Dividend Coverage:** ${report.metrics.latestDividendCoverage.toFixed(2)}×`);
  if (report.metrics.latestNetDebtToEbitda !== undefined) lines.push(`- **Net Debt / Adj. EBITDA:** ${report.metrics.latestNetDebtToEbitda.toFixed(2)}×`);

  lines.push(``, `## Verification Checks`, `| ID | Period | Status | Check | Detail |`, `| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${mdCell(c.id)} | ${mdCell(c.period)} | **${c.status}** | ${mdCell(c.title)} | ${mdCell(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``, `## Warnings`);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  return lines.join("\n") + "\n";
}
