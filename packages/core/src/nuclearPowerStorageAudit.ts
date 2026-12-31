/**
 * Crossfoot v12.2.0 (ALL-TIME HISTORIC 100-PILLAR IC DEAL-ROOM [100×1%=100% EXACT!!] · 1,350 Canonical Functions!)
 * Commercial Engine #100: Institutional Nuclear Generation, Uranium Mining/Enrichment, Grid Battery Storage (BESS) & Hyperscale Power Infrastructure Audit Engine
 *
 * Covers global institutional nuclear power fleets, uranium/SWU fuel cycle, grid-scale BESS OEMs & hyperscale power infrastructure:
 *  - Nuclear Generation Fleets: Constellation Energy (CEG), Vistra Corp (VST Nuclear), Talen Energy (TLN), PSEG Nuclear, EDF Nuclear, Bruce Power, CGN Power, CNNP, Fortum, Oklo, NuScale Power, TerraPower, Kairos Power, X-energy
 *  - Uranium Mining & Enrichment (SWU): Cameco (CCJ), Kazatomprom (KAP), Centrus Energy (LEU), BWX Technologies (BWXT), Urenco, Orano, NexGen Energy, Paladin Energy, Boss Energy, Uranium Energy Corp (UEC), Energy Fuels, Denison Mines
 *  - Grid Battery Storage (BESS) & Power Infra OEMs: Fluence Energy (FLNC), Tesla Energy / Megapack, GE Vernova (GEV), Sungrow Power, Eos Energy, Stem Inc., NextEra Energy Resources, AES Clean Energy, Brookfield Renewable, Clearway Energy, Ormat Technologies
 *
 * 14 Institutional Reconciliation Proofs + 5 Subsector-Tiered AMBER Watches + Formula/Mixed-Currency & Domain Guards:
 *  1. NUC_REV_MIX_PROOF: Nuclear Generation/PPA + Uranium/SWU Fuel + Grid BESS/Storage + Other Power = Total Revenue; Core Nuclear/Power Mix %
 *  2. NUC_FLEET_GEN_PROOF: Installed Capacity (MW) × Period Hours × Capacity Factor % = Net Generation (MWh); Net Generation (MWh) × Realized Price ($/MWh) + Nuclear PTC/ZEC Credits = Nuclear Generation Revenue
 *  3. NUC_FUEL_SWU_PROOF: Uranium Volume Sold (M lbs U3O8) × Realized Price ($/lb) = Uranium Revenue; Enrichment Volume (SWU) × Realized Price ($/SWU) = SWU Enrichment Revenue
 *  4. NUC_BESS_BACKLOG_PROOF: Beginning BESS/Power Backlog + New Orders − Project/BESS Revenue Recognized = Ending Backlog; Book-to-Bill Ratio; BESS Deployed (GWh) × Price ($/kWh) = BESS Revenue
 *  5. NUC_BACKLOG_CARRYFORWARD_PROOF: Series-grouped (FY/Q/H) Consecutive Period Ending Backlog → Next Period Beginning Backlog
 *  6. NUC_UNIT_COST_PROOF: Nuclear Fuel Cost ($/MWh) + Non-Fuel O&M Cost ($/MWh) = Total Generation Cost ($/MWh); Generation (MWh) × Total Unit Cost ($/MWh) = Direct Generation Cost
 *  7. NUC_GROSS_MARGIN_PROOF: Total Revenue − Cost of Power & Fuel = Gross Profit; Gross Margin %
 *  8. NUC_EBITDA_BRIDGE_PROOF: Operating Income (EBIT) + D&A + EBITDA Adjustments = Adj. EBITDA; Adj. EBITDA Margin %
 *  9. NUC_CAPEX_SPLIT_PROOF: Nuclear Maintenance/Refueling CapEx + Growth/BESS/SMR CapEx = Total CapEx; CapEx Intensity %
 * 10. NUC_FCF_CONV_PROOF: Operating Cash Flow − Total CapEx = Free Cash Flow; FCF Conversion % = FCF ÷ Adj. EBITDA
 * 11. NUC_ARO_TRUST_PROOF: Nuclear Decommissioning Trust (NDT) Fair Value ÷ Asset Retirement Obligation (ARO) = NDT Coverage Ratio %; Net Underfunded ARO = Max(0, ARO − NDT)
 * 12. NUC_CONTRACTED_MIX_PROOF: Contracted/Hyperscale PPA Mix % + Merchant/Spot Mix % = 100.0%
 * 13. NUC_NET_DEBT_PROOF: Total Debt − Unrestricted Cash = Net Debt; Net Debt / Annualized Adj. EBITDA
 * 14. NUC_INTEREST_COVERAGE_PROOF: Adj. EBITDA ÷ Interest Expense = Interest Coverage Ratio
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type NucSubsector =
  | "NUCLEAR_GENERATION"
  | "URANIUM_NUCLEAR_FUEL"
  | "GRID_STORAGE_BESS_OEM"
  | "GENERAL_NUCLEAR_POWER_INFRA";

export type NucAuditCheckKind =
  | "NUC_REV_MIX_PROOF"
  | "NUC_FLEET_GEN_PROOF"
  | "NUC_FUEL_SWU_PROOF"
  | "NUC_BESS_BACKLOG_PROOF"
  | "NUC_BACKLOG_CARRYFORWARD_PROOF"
  | "NUC_UNIT_COST_PROOF"
  | "NUC_GROSS_MARGIN_PROOF"
  | "NUC_EBITDA_BRIDGE_PROOF"
  | "NUC_CAPEX_SPLIT_PROOF"
  | "NUC_FCF_CONV_PROOF"
  | "NUC_ARO_TRUST_PROOF"
  | "NUC_CONTRACTED_MIX_PROOF"
  | "NUC_NET_DEBT_PROOF"
  | "NUC_INTEREST_COVERAGE_PROOF"
  | "NUC_WATCH_CAPACITY_FACTOR"
  | "NUC_WATCH_NDT_COVERAGE"
  | "NUC_WATCH_EBITDA_MARGIN"
  | "NUC_WATCH_BACKLOG_BTB"
  | "NUC_WATCH_LEVERAGE"
  | "NUC_DOMAIN_PROOF"
  | "NUC_EVAL_ERROR";

export interface NucAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface NucAuditCheck {
  id: string;
  kind: NucAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "RATE" | "COUNT";
  refs: NucAuditRef[];
}

export interface NucPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: NucSubsector;
  moneyScale: number;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  nuclearGenRev?: number;
  uraniumFuelRev?: number;
  bessStorageRev?: number;
  otherPowerRev?: number;
  totalRevenue?: number;
  coreNuclearPowerMixPct?: number;
  installedCapacityMw?: number;
  capacityFactorPct?: number;
  netGenerationMwh?: number;
  realizedPowerPricePerMwh?: number;
  ptcZecCredits?: number;
  uraniumVolumeLbs?: number;
  realizedUraniumPricePerLb?: number;
  swuVolume?: number;
  realizedSwuPrice?: number;
  swuEnrichmentRev?: number;
  bessDeployedGwh?: number;
  bessPricePerKwh?: number;
  begBacklog?: number;
  newOrders?: number;
  endBacklog?: number;
  bookToBillRatio?: number;
  fuelCostPerMwh?: number;
  omCostPerMwh?: number;
  totalGenCostPerMwh?: number;
  directGenCost?: number;
  costOfPowerFuel?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  depreciationAmort?: number;
  ebitdaAdj?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  maintRefuelCapex?: number;
  growthBessCapex?: number;
  totalCapex?: number;
  capexIntensityPct?: number;
  operatingCashFlow?: number;
  freeCashFlow?: number;
  fcfConversionPct?: number;
  ndtFairValue?: number;
  aroLiability?: number;
  ndtCoveragePct?: number;
  netUnderfundedAro?: number;
  contractedPpaMixPct?: number;
  merchantSpotMixPct?: number;
  interestExpense?: number;
  interestCoverage?: number;
  totalDebt?: number;
  unrestrictedCash?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface NucAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: NucSubsector;
  subsectorLabel: string;
  primaryLatestPeriod?: string;
  latestTotalRevenue?: number;
  latestCapacityFactorPct?: number;
  latestNetGenerationMwh?: number;
  latestRealizedPowerPrice?: number;
  latestEndBacklog?: number;
  latestBookToBill?: number;
  latestGrossMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestNdtCoveragePct?: number;
  latestFcfConversionPct?: number;
  latestInterestCoverage?: number;
  latestNetDebtToEbitda?: number;
}

export interface NucAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: NucAuditMetrics;
  schedule: NucPeriodSchedule[];
  checks: NucAuditCheck[];
  warnings: string[];
}

export interface NucAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface NucAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "NUC_GEN_REV"
  | "URANIUM_REV"
  | "SWU_REV"
  | "BESS_REV"
  | "OTHER_REV"
  | "TOTAL_REV"
  | "CORE_MIX_PCT"
  | "INSTALLED_MW"
  | "CAP_FACTOR_PCT"
  | "NET_GEN_MWH"
  | "REALIZED_MWH_PRICE"
  | "PTC_ZEC_CREDITS"
  | "URANIUM_LBS"
  | "URANIUM_PRICE_LB"
  | "SWU_VOL"
  | "SWU_PRICE"
  | "BESS_GWH"
  | "BESS_PRICE_KWH"
  | "BEG_BACKLOG"
  | "NEW_ORDERS"
  | "END_BACKLOG"
  | "BOOK_TO_BILL"
  | "FUEL_COST_MWH"
  | "OM_COST_MWH"
  | "TOTAL_COST_MWH"
  | "DIRECT_GEN_COST"
  | "COST_OF_POWER"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "OP_INCOME"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "MAINT_CAPEX"
  | "GROWTH_CAPEX"
  | "TOTAL_CAPEX"
  | "CAPEX_INTENSITY_PCT"
  | "CFO"
  | "FCF"
  | "FCF_CONV_PCT"
  | "NDT_FAIR_VALUE"
  | "ARO_LIABILITY"
  | "NDT_COVERAGE_PCT"
  | "NET_UNDERFUNDED_ARO"
  | "CONTRACTED_MIX_PCT"
  | "MERCHANT_MIX_PCT"
  | "INT_EXP"
  | "INT_COV"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex: number;
  rawText: string;
  ref: NucAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: NucAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: NucSubsector;
  rowPctUsesPoints: Map<number, boolean>;
  rowDecimalPctMap: Map<number, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    yearNum?: number;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: NucAuditRef }>;
  }>;
}

const COUNT_KEYS = new Set<FieldKey>([
  "INSTALLED_MW",
  "NET_GEN_MWH",
  "URANIUM_LBS",
  "SWU_VOL",
  "BESS_GWH",
]);

const UNIT_RATE_KEYS = new Set<FieldKey>([
  "REALIZED_MWH_PRICE",
  "URANIUM_PRICE_LB",
  "SWU_PRICE",
  "BESS_PRICE_KWH",
  "FUEL_COST_MWH",
  "OM_COST_MWH",
  "TOTAL_COST_MWH",
]);

const PCT_KEYS = new Set<FieldKey>([
  "CORE_MIX_PCT",
  "CAP_FACTOR_PCT",
  "GROSS_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "CAPEX_INTENSITY_PCT",
  "FCF_CONV_PCT",
  "NDT_COVERAGE_PCT",
  "CONTRACTED_MIX_PCT",
  "MERCHANT_MIX_PCT",
]);

const RATIO_KEYS = new Set<FieldKey>(["BOOK_TO_BILL", "INT_COV", "NET_DEBT_EBITDA"]);
const NON_MONEY_KEYS = new Set<FieldKey>([...COUNT_KEYS, ...UNIT_RATE_KEYS, ...PCT_KEYS, ...RATIO_KEYS]);

export function formatNucSubsectorLabel(sub: NucSubsector): string {
  switch (sub) {
    case "NUCLEAR_GENERATION":
      return "Nuclear Power Generation Fleet";
    case "URANIUM_NUCLEAR_FUEL":
      return "Uranium Mining & SWU Fuel Cycle";
    case "GRID_STORAGE_BESS_OEM":
      return "Grid Battery Storage (BESS) & Power Infra";
    default:
      return "Nuclear, Uranium & Grid Power Infrastructure";
  }
}

export function formatNucCurrencySymbol(ccy: string): string {
  const c = (ccy || "USD").toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY") return "¥";
  if (c === "CAD") return "C$";
  if (c === "CHF") return "CHF ";
  if (c === "AUD") return "A$";
  if (c === "NZD") return "NZ$";
  if (c === "MXN") return "MX$";
  if (c === "BRL") return "R$";
  if (c === "SGD") return "S$";
  if (c === "HKD") return "HK$";
  if (c === "CNY" || c === "RMB") return "CN¥";
  if (c === "INR") return "₹";
  return `${c} `;
}

export function formatNucMoney(val: number, ccy = "USD"): string {
  const sym = formatNucCurrencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtNum(v: number, digits = 2): string {
  return Number.isFinite(v)
    ? v.toLocaleString("en-US", { minimumFractionDigits: digits, maximumFractionDigits: digits })
    : "—";
}

function stripPeerBenchmarkText(s: string): string {
  // RT112-09: Stop ex./peer/partner stripping BEFORE currency/scale tags so "Cameco — ex. Inkai JV C$ in millions" keeps "C$ in millions"!
  return s
    .replace(
      /\b(?:vs\.?|versus|peers?:|benchmark(?:ed|s)?\s+(?:against|to)|compared\s+(?:with|to)|partner(?:ed|ship|ing)?\s+(?:with|w\/)|(?:ppa|power\s+purchase\s+agreement)\s+(?:with|for))\s+[^()\n;]*/gi,
      " ",
    )
    .replace(
      /\bex(?:cluding)?\.?\s+(?:(?!(?:in\s+(?:millions?|billions?|thousands?)|(?:us|c|a|nz|mx|r|s|hk)\$|[$€£¥₹]|\b(?:usd|cad|aud|nzd|mxn|brl|sgd|hkd|cny|rmb|eur|gbp|chf|jpy|inr)\b))[^()\n;])*/gi,
      " ",
    )
    .replace(/\(\s*(?:vs\.?|versus|peers?|benchmark|partner(?:ed|ship|ing)?)[^)]*\)/gi, " ");
}

function detectCurrencyFromText(text: string): string | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const cl of parenClauses) {
    if (/\bus\$|\busd\b/i.test(cl)) return "USD";
    if (/\bc\$|\bcad\b/i.test(cl)) return "CAD";
    if (/\ba\$|\baud\b/i.test(cl)) return "AUD";
    if (/\bnz\$|\bnzd\b/i.test(cl)) return "NZD";
    if (/\bmx\$|\bmxn\b/i.test(cl)) return "MXN";
    if (/\br\$|\bbrl\b/i.test(cl)) return "BRL";
    if (/\bs\$|\bsgd\b/i.test(cl)) return "SGD";
    if (/\bhk\$|\bhkd\b/i.test(cl)) return "HKD";
    if (/\bcny\b|\brmb\b|cn¥/i.test(cl)) return "CNY";
    if (/\beur\b|€/i.test(cl)) return "EUR";
    if (/\bgbp\b|£/i.test(cl)) return "GBP";
    if (/\bchf\b/i.test(cl)) return "CHF";
    if (/\binr\b|₹/i.test(cl)) return "INR";
    if (/\bjpy\b|¥/i.test(cl)) return "JPY";
    if (/\$/.test(cl)) return "USD";
  }
  if (/\bus\$|\busd\b/i.test(s)) return "USD";
  if (/\bc\$|\bcad\b/i.test(s)) return "CAD";
  if (/\ba\$|\baud\b/i.test(s)) return "AUD";
  if (/\bnz\$|\bnzd\b/i.test(s)) return "NZD";
  if (/\bmx\$|\bmxn\b/i.test(s)) return "MXN";
  if (/\br\$|\bbrl\b/i.test(s)) return "BRL";
  if (/\bs\$|\bsgd\b/i.test(s)) return "SGD";
  if (/\bhk\$|\bhkd\b/i.test(s)) return "HKD";
  if (/\bcny\b|\brmb\b|cn¥/i.test(s)) return "CNY";
  if (/\beur\b|€/i.test(s)) return "EUR";
  if (/\bgbp\b|£/i.test(s)) return "GBP";
  if (/\bchf\b/i.test(s)) return "CHF";
  if (/\binr\b|₹/i.test(s)) return "INR";
  if (/\bjpy\b|¥/i.test(s)) return "JPY";
  if (/(?:^|[\s(])\$(?=\s*(?:in\b|millions?|billions?|thousands?|mm\b|mn\b|bn\b|m\b|b\b|k\b|\d|\/|\)))/i.test(s)) return "USD";
  return undefined;
}

function detectCurrencyFromNumFmt(fmt?: string): string | undefined {
  if (!fmt) return undefined;
  const f = fmt.replace(/"[^"]*"/g, "");
  if (/\[\$€|\u20AC/.test(f)) return "EUR";
  if (/\[\$£|\u00A3/.test(f)) return "GBP";
  if (/\[\$CN¥|\[\$CNY|\[\$RMB/i.test(f)) return "CNY";
  if (/\[\$¥|\u00A5/.test(f)) return "JPY";
  if (/\[\$₹|\u20B9/.test(f)) return "INR";
  if (/\[\$HK\$|\[\$HKD/i.test(f)) return "HKD";
  if (/\[\$NZ\$|\[\$NZD/i.test(f)) return "NZD";
  if (/\[\$MX\$|\[\$MXN/i.test(f)) return "MXN";
  if (/\[\$R\$|\[\$BRL/i.test(f)) return "BRL";
  if (/\[\$S\$|\[\$SGD/i.test(f)) return "SGD";
  if (/\[\$A\$|\[\$AUD/i.test(f)) return "AUD";
  if (/\[\$C\$|\[\$CAD/i.test(f)) return "CAD";
  if (/\[\$CHF/i.test(f)) return "CHF";
  if (/\[\$\$|\$/.test(f)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  const s = stripPeerBenchmarkText(text);
  const parenClauses = [...s.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      // RT112-02: Strip trailing "except per MWh/lb/kWh" BEFORE checking scale & accept leading-unit (M$)/(B$)/(K$)!
      const cl = part.replace(/\bexcept\s+per\s+[^;,)]+/gi, "").trim();
      if (!cl || /\bper\s+(?:mwh|kwh|lb|swu|mw|gwh)\b/i.test(cl)) continue;
      if (/\b(?:billions?|bn)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud|hkd|cny)\s*b\b|\bbn?\s*[$€£¥₹]/i.test(cl)) return 1e9;
      if (/\b(?:millions?|mm|mn)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud|hkd|cny)\s*m\b|\b(?:m|mm|mn)\s*[$€£¥₹]/i.test(cl)) return 1e6;
      if (/\b(?:thousands?|000s?)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud|hkd|cny)\s*k\b|\bk\s*[$€£¥₹]/i.test(cl)) return 1e3;
    }
  }
  const sNoExcept = s.replace(/\bexcept\s+per\s+[^;,)\n]+/gi, "");
  if (/\bin\s+(?:[$€£¥₹]?\s*)?(?:billions?|bn)\b/i.test(sNoExcept)) return 1e9;
  if (/\bin\s+(?:[$€£¥₹]?\s*)?(?:millions?|mm|mn)\b/i.test(sNoExcept)) return 1e6;
  if (/\bin\s+(?:[$€£¥₹]?\s*)?(?:thousands?|000s?)\b/i.test(sNoExcept)) return 1e3;
  return undefined;
}

function detectCountScaleFromText(text: string): number | undefined {
  const parenClauses = [...text.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const cl of parenClauses) {
    if (/\b(?:billions?|bn)\b/i.test(cl)) return 1e9;
    if (/\b(?:millions?|mm|mn|m\s+(?:mwh|lbs?|swu|kwh))\b/i.test(cl)) return 1e6;
    if (/\b(?:thousands?|000s?|k\s+(?:mwh|lbs?|swu))\b/i.test(cl)) return 1e3;
  }
  if (/\b(?:in\s+millions?|millions?\s+of\s+(?:mwh|lbs?|swu))\b/i.test(text)) return 1e6;
  if (/\b(?:in\s+thousands?|thousands?\s+of\s+(?:mwh|lbs?|swu))\b/i.test(text)) return 1e3;
  return undefined;
}

function detectRowScaleOverride(
  label: string,
  key: FieldKey,
  sectionMoneyScale: number,
  sectionCountScale: number,
): number | undefined {
  if (PCT_KEYS.has(key) || RATIO_KEYS.has(key) || UNIT_RATE_KEYS.has(key)) return 1;
  if (COUNT_KEYS.has(key)) {
    const inlineCnt = detectCountScaleFromText(label);
    if (inlineCnt !== undefined) return inlineCnt;
    // Unit-specific conversions: GW -> MW (1e3), kW -> MW (1e-3), TWh -> MWh (1e6), GWh -> MWh (1e3), MWh -> GWh (1e-3), kWh -> GWh (1e-6) (RT112-11)
    if (key === "INSTALLED_MW" && /\(\s*gw\s*\)|\bin\s+gw\b/i.test(label)) return 1e3;
    if (key === "INSTALLED_MW" && /\(\s*kw\s*\)|\bin\s+kw\b/i.test(label)) return 1e-3;
    if (key === "NET_GEN_MWH" && /\(\s*twh\s*\)|\bin\s+twh\b/i.test(label)) return 1e6;
    if (key === "NET_GEN_MWH" && /\(\s*gwh\s*\)|\bin\s+gwh\b/i.test(label)) return 1e3;
    if (key === "BESS_GWH" && /\(\s*mwh\s*\)|\bin\s+mwh\b/i.test(label)) return 1e-3;
    if (key === "BESS_GWH" && /\(\s*kwh\s*\)|\bin\s+kwh\b/i.test(label)) return 1e-6;
    if (key === "URANIUM_LBS" && /\b(?:m\s*lbs?|mm\s*lbs?|million\s+lbs?|millions?)\b/i.test(label)) return 1e6;
    if (key === "SWU_VOL" && /\b(?:m\s*swu|million\s+swu)\b/i.test(label)) return 1e6;
    if (key === "SWU_VOL" && /\b(?:k\s*swu|thousand\s+swu)\b/i.test(label)) return 1e3;
    return sectionCountScale;
  }
  const inlineMoney = detectMoneyScaleFromText(label);
  if (inlineMoney !== undefined) return inlineMoney;
  return sectionMoneyScale !== 1 ? sectionMoneyScale : undefined;
}

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

function parseNumericToken(
  raw: string,
  euLocale = false,
): { value: number; fromPctString: boolean; hasInlineMult: boolean; ccy?: string } | null {
  const s0 = raw.trim();
  if (!s0 || s0 === "-" || s0 === "—" || s0 === "–" || /^n\/?a$/i.test(s0) || /^nm$/i.test(s0) || isErrorToken(s0)) {
    return null;
  }
  let ccy: string | undefined;
  if (/\bUS\$|\bUSD\b/i.test(s0)) ccy = "USD";
  else if (/\bC\$|\bCAD\b/i.test(s0)) ccy = "CAD";
  else if (/\bA\$|\bAUD\b/i.test(s0)) ccy = "AUD";
  else if (/\bNZ\$|\bNZD\b/i.test(s0)) ccy = "NZD";
  else if (/\bMX\$|\bMXN\b/i.test(s0)) ccy = "MXN";
  else if (/\bR\$|\bBRL\b/i.test(s0)) ccy = "BRL";
  else if (/\bS\$|\bSGD\b/i.test(s0)) ccy = "SGD";
  else if (/\bHK\$|\bHKD\b/i.test(s0)) ccy = "HKD";
  else if (/\bCNY\b|\bRMB\b|CN¥/i.test(s0)) ccy = "CNY";
  else if (/€|\bEUR\b/i.test(s0)) ccy = "EUR";
  else if (/£|\bGBP\b/i.test(s0)) ccy = "GBP";
  else if (/¥|\bJPY\b/i.test(s0)) ccy = "JPY";
  else if (/₹|\bINR\b/i.test(s0)) ccy = "INR";
  else if (/\bCHF\b/i.test(s0)) ccy = "CHF";
  else if (/\$/.test(s0)) ccy = "USD";

  let s = s0.replace(/^(?:US\$|C\$|A\$|NZ\$|MX\$|R\$|S\$|HK\$|CN¥|CHF|EUR|GBP|JPY|INR|CAD|AUD|USD|CNY|RMB|[$€£¥₹])\s*/i, "");
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  s = s.replace(/^(?:US\$|C\$|A\$|NZ\$|MX\$|R\$|S\$|HK\$|CN¥|[$€£¥₹])\s*/i, "");
  if (s.startsWith("-")) {
    neg = !neg;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
  }

  let fromPctString = false;
  if (s.endsWith("%")) {
    fromPctString = true;
    s = s.slice(0, -1).trim();
  }
  s = s.replace(/[x×]\s*$/i, "").replace(/\s*(?:mwh|kwh|gwh|mw|gw|twh|lbs?|swu|days?|bps)\s*$/i, "").trim();

  let mult = 1;
  let hasInlineMult = false;
  const mMatch = s.match(/^([0-9.,\s]+)\s*(bn|b|mm|mn|m|k)\b$/i);
  if (mMatch) {
    s = mMatch[1]!.trim();
    const u = mMatch[2]!.toLowerCase();
    hasInlineMult = true;
    if (u === "b" || u === "bn") mult = 1e9;
    else if (u === "m" || u === "mm" || u === "mn") mult = 1e6;
    else if (u === "k") mult = 1e3;
  }

  s = s.replace(/\s+/g, "");
  if (!/^[0-9.,]+$/.test(s)) return null;

  if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (euLocale) {
    if (s.includes(",") && s.includes(".")) {
      if (s.lastIndexOf(",") > s.lastIndexOf(".")) s = s.replace(/\./g, "").replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if (s.includes(",")) {
      if (/^\d{1,3}(?:,\d{3})+$/.test(s)) s = s.replace(/,/g, "");
      else s = s.replace(",", ".");
    } else if (/^\d{1,3}(?:\.\d{3})+$/.test(s)) {
      s = s.replace(/\./g, "");
    }
  } else {
    if (s.includes(",") && s.includes(".")) {
      if (s.lastIndexOf(",") > s.lastIndexOf(".")) s = s.replace(/\./g, "").replace(",", ".");
      else s = s.replace(/,/g, "");
    } else if (s.includes(",")) {
      if (/^\d+,\d{1,2}$/.test(s) && !/^\d{1,3},\d{3}$/.test(s)) s = s.replace(",", ".");
      else s = s.replace(/,/g, "");
    }
  }

  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  return { value: (neg ? -1 : 1) * num * mult, fromPctString, hasInlineMult, ccy };
}

function detectPeriodLabel(raw: string): {
  label: string;
  ann: number;
  seq: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  isYtdOrPartial: boolean;
  yearNum?: number;
} | null {
  const s = raw.trim().replace(/\s+/g, " ");
  if (!s || s.length > 48) return null;
  if (/\b(?:vs\.?|var(?:iance)?|change|yoy|qoq|delta|diff|bps|%|budget|plan|target)\b/i.test(s)) return null;

  const qMatch = s.match(/^(?:(?:Q([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?)|(?:(?:FY\s*)?(\d{4})\s*Q([1-4])[AEFP]?))$/i);
  if (qMatch) {
    const q = Number(qMatch[1] ?? qMatch[4]);
    let yr = Number(qMatch[2] ?? qMatch[3]);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) {
      return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: false, yearNum: yr };
    }
  }
  const hMatch = s.match(/^(?:(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?|(?:FY\s*)?(\d{4})\s*(?:([12])H|H([12]))[AEFP]?)$/i);
  if (hMatch) {
    const h = Number(hMatch[1] ?? hMatch[2] ?? hMatch[5] ?? hMatch[6]);
    let yr = Number(hMatch[3] ?? hMatch[4]);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) {
      return { label: `H${h} ${yr}`, ann: 2, seq: yr * 100 + h * 20, seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: false, yearNum: yr };
    }
  }
  const mMatch = s.match(/^(?:9M|YTD|6M|3M)\s*['’]?(\d{2,4})[AEFP]?$/i);
  if (mMatch) {
    let yr = Number(mMatch[1]);
    if (yr < 100) yr += 2000;
    const months = /^9M/i.test(s) ? 9 : /^6M/i.test(s) ? 6 : /^3M/i.test(s) ? 3 : 9;
    if (yr >= 1990 && yr <= 2100) {
      return { label: s.toUpperCase(), ann: 12 / months, seq: yr * 100 + months * 3, seriesKey: "YTD", seqStep: yr * 12 + months, isYtdOrPartial: true, yearNum: yr };
    }
  }
  const ltmMatch = s.match(/^(?:LTM|TTM)\s*(?:Q([1-4])\s*)?['’]?(\d{2,4})?[AEFP]?$/i);
  if (ltmMatch) {
    let yr = ltmMatch[2] ? Number(ltmMatch[2]) : 2099;
    if (yr < 100) yr += 2000;
    return { label: s.toUpperCase(), ann: 1, seq: yr * 100 + 99, seriesKey: "LTM", seqStep: yr, isYtdOrPartial: false, yearNum: yr < 2099 ? yr : undefined };
  }
  const fyMatch = s.match(/^(?:(?:FY|CY|F)\s*['’]?(\d{2,4})[AEFP]?|(?:Year\s+Ended\s+(?:Dec(?:ember)?|Mar(?:ch)?|Jun(?:e)?|Sep(?:tember)?)\.?\s*\d{0,2},?\s*)?(\d{4})[AEFP]?)$/i);
  if (fyMatch) {
    let yr = Number(fyMatch[1] ?? fyMatch[2]);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) {
      return { label: `FY ${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false, yearNum: yr };
    }
  }
  return null;
}

interface RowClass {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  isNucSpecific?: boolean;
  negateIfPositive?: boolean;
}

function classifyNucRow(rawLabel: string): RowClass | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 130) return null;
  if (/^\s*(?:note|memo|source|comment|footnote|per\s+share|eps|diluted\s+shares)\b/i.test(low)) return null;

  // 1. Nuclear Fleet Capacity, Capacity Factor, Generation & Realized Power Price + PTC/ZEC
  if (/\b(?:nuclear\s+)?(?:fleet\s+)?capacity\s+factor\b/i.test(low) && !/\b(?:change|yoy|bps|target)\b/i.test(low)) {
    return { key: "CAP_FACTOR_PCT", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:installed\s+(?:nuclear\s+|power\s+|generation\s+)?capacity|nuclear\s+fleet\s+capacity|net\s+generating\s+capacity|owned\s+nuclear\s+capacity)\b/i.test(low) && !/%|\b(?:factor|utilization|change|yoy)\b/i.test(low)) {
    return { key: "INSTALLED_MW", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:net\s+(?:nuclear\s+)?generation|nuclear\s+(?:power\s+)?generation(?:\s+volume)?|electricity\s+generated|power\s+output\s*\(mwh\)|total\s+generation\s*\((?:mwh|twh|gwh)\))/i.test(low) && !/%|\b(?:revenue|sales|cost|expense|price|per\s+mwh|capacity\s+factor|margin|change|yoy)\b/i.test(low)) {
    return { key: "NET_GEN_MWH", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:realized\s+(?:power|nuclear|electricity|ppa)\s+price|average\s+realized\s+price\s+per\s+mwh|revenue\s+per\s+mwh|power\s+price\s*\([^)]*\/mwh\))/i.test(low) && !/%|\b(?:cost|expense|fuel|o&m|change|yoy)\b/i.test(low)) {
    return { key: "REALIZED_MWH_PRICE", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  // RT112-07: Exclude /mwh unit rates from PTC_ZEC_CREDITS, /lb from URANIUM_LBS, /swu from SWU_VOL!
  if (/\b(?:nuclear\s+ptc|production\s+tax\s+credits?|zero\s+emission\s+credits?|\bzec\b\s+revenues?|\bptc\b\s*(?:&|and|\/)\s*\bzec\b|ira\s+nuclear\s+(?:ptc|credits?))\b/i.test(low) && !/%|\/mwh\b|\b(?:per\s+mwh|rate|change|yoy)\b/i.test(low)) {
    return { key: "PTC_ZEC_CREDITS", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }

  // 2. Uranium Mining & SWU Enrichment Metrics
  if (/\b(?:uranium\s+(?:volume|sales\s+volume|deliveries|production)|u3o8\s+(?:sold|volume|deliveries))\b/i.test(low) && !/%|\/lb\b|\b(?:revenue|price|cost|per\s+lb|change|yoy)\b/i.test(low)) {
    return { key: "URANIUM_LBS", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:realized\s+uranium\s+price|average\s+realized\s+price\s+per\s+lb|uranium\s+price\s*\([^)]*\/lb\)|u3o8\s+realized\s+price)/i.test(low) && !/%|\b(?:cost|change|yoy)\b/i.test(low)) {
    return { key: "URANIUM_PRICE_LB", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:swu\s+(?:volume|deliveries|sales\s+volume)|enrichment\s+(?:volume|swu\s+sold))\b/i.test(low) && !/%|\/swu\b|\b(?:revenue|price|cost|per\s+swu|change|yoy)\b/i.test(low)) {
    return { key: "SWU_VOL", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:realized\s+swu\s+price|enrichment\s+price\s+per\s+swu|average\s+price\s+per\s+swu|swu\s+price)\b/i.test(low) && !/%|\b(?:cost|change|yoy)\b/i.test(low)) {
    return { key: "SWU_PRICE", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }

  // 3. Grid BESS Deployment & Backlog / Book-to-Bill
  if (/\b(?:bess\s+(?:deployed|deployments?|shipments?|volume)|energy\s+storage\s+(?:deployed|deployments?)|battery\s+storage\s+deployed|megapack\s+deployments?)\b/i.test(low) && !/%|\b(?:revenue|price|backlog|orders?|cost|change|yoy)\b/i.test(low)) {
    return { key: "BESS_GWH", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:bess\s+(?:realized\s+)?price|battery\s+storage\s+price|storage\s+price\s+per\s+kwh|realized\s+price\s+per\s+kwh|asp\s+per\s+kwh)\b/i.test(low) && !/%|\b(?:cost|change|yoy)\b/i.test(low)) {
    return { key: "BESS_PRICE_KWH", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:book-?to-?bill(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "BOOK_TO_BILL", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:beginning|opening)\s+(?:bess\s+|energy\s+storage\s+|power\s+|nuclear\s+|project\s+)?backlog\b/i.test(low) && !/%|\(\s*(?:gwh|mwh|mw|units?)\s*\)|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "BEG_BACKLOG", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:new\s+(?:bess\s+|storage\s+|power\s+|nuclear\s+)?orders?|order\s+intake|bookings?)\b/i.test(low) && !/%|\(\s*(?:gwh|mwh|mw|units?)\s*\)|\b(?:backlog|book-?to-?bill|change|yoy)\b/i.test(low)) {
    return { key: "NEW_ORDERS", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:ending|closing|total)?\s*(?:bess\s+|energy\s+storage\s+|power\s+|nuclear\s+|project\s+)?backlog(?:\s+value)?\b/i.test(low) && !/%|\(\s*(?:gwh|mwh|mw|units?|years?|months?)\s*\)|\b(?:beginning|opening|change|yoy|book-?to-?bill|ratio|coverage|turnover|burn|conversion|years?|months?|margin|growth|run-?rate)\b/i.test(low)) {
    return { key: "END_BACKLOG", priority: /\b(?:ending|closing|value)\b/i.test(low) ? 5 : 4, isStrongSignal: true };
  }

  // 4. Nuclear Decommissioning Trust (NDT) & Asset Retirement Obligation (ARO)
  if (/\b(?:ndt\s+coverage|decommissioning\s+trust\s+coverage|aro\s+funding\s+ratio|trust\s+coverage\s+ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "NDT_COVERAGE_PCT", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:net\s+underfunded\s+aro|underfunded\s+decommissioning\s+obligation)\b/i.test(low) && !/%/.test(low)) {
    return { key: "NET_UNDERFUNDED_ARO", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:nuclear\s+decommissioning\s+trust(?:\s+(?:fair\s+value|assets?|fund))?|\bndt\b\s+(?:fair\s+value|assets?|balance))\b/i.test(low) && !/%|\b(?:coverage|ratio|contribution|return|change|yoy)\b/i.test(low)) {
    return { key: "NDT_FAIR_VALUE", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:(?:nuclear\s+)?(?:asset\s+retirement\s+obligation|decommissioning\s+(?:aro|liability|obligation))|\baro\b\s+liability)\b/i.test(low) && !/%|\b(?:underfunded|coverage|accretion|trust|change|yoy)\b/i.test(low)) {
    return { key: "ARO_LIABILITY", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }

  // 5. Contracted / Hyperscale PPA vs Merchant Mix %
  if (/\b(?:contracted|hyperscale\s+ppa|hedged|ppa)\s+(?:generation\s+|power\s+|revenue\s+)?mix\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CONTRACTED_MIX_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:merchant|spot|unhedged)\s+(?:generation\s+|power\s+|revenue\s+)?mix\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "MERCHANT_MIX_PCT", priority: 5, isStrongSignal: true };
  }

  // 6. Unit Generation Costs ($/MWh) & Direct Generation Cost
  if (/\b(?:nuclear\s+fuel\s+cost|fuel\s+cost)\s*(?:per\s+mwh\b|\([^)]*\/mwh\))/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "FUEL_COST_MWH", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:non-?fuel\s+o\s*&\s*m|o\s*&\s*m|operating\s+&\s+maintenance)(?:\s+cost)?\s*(?:per\s+mwh\b|\([^)]*\/mwh\))/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "OM_COST_MWH", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:total\s+(?:nuclear\s+)?(?:generation|operating|production)\s+cost|all-?in\s+generation\s+cost)\s*(?:per\s+mwh\b|\([^)]*\/mwh\))/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_COST_MWH", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  if (/\b(?:direct\s+(?:nuclear\s+)?generation\s+cost|nuclear\s+fuel\s*(?:&|and)\s*o\s*&\s*m\s+cost)\b/i.test(low) && !/%|\b(?:per\s+mwh|\/mwh|change|yoy)\b/i.test(low)) {
    return { key: "DIRECT_GEN_COST", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }

  // 7. Revenue Mix & Core Mix %
  if (/\b(?:core\s+(?:nuclear|power)\s+mix|nuclear\s+(?:revenue\s+)?mix)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CORE_MIX_PCT", priority: 5, isStrongSignal: true, isNucSpecific: true };
  }
  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|per\s+(?:mwh|kwh|lb|swu)|cost\s+of|backlog|orders?|ptc|zec|credits?)\b/i;
  if (
    (/\b(?:total\s+(?:operating\s+|net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?revenues?|net\s+revenues?)\b/i.test(low) ||
      /^\s*(?:revenues?|net\s+revenues?)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !revExcl.test(low) &&
    !/\b(?:nuclear|uranium|swu|enrichment|bess|battery|storage|power\s+generation|other)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  // RT112-07: Route SWU_REV through the same hitCnt === 1 ambiguity guard so "Nuclear Fuel & Enrichment Revenue" is NOT forced into SWU_REV!
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesNuc = /\b(?:nuclear\s+(?:power\s+|generation\s+|fleet\s+|ppa\s+)?revenues?|zero-?carbon\s+generation\s+revenues?|hyperscale\s+ppa\s+revenues?|smr\s+power\s+revenues?)\b/i.test(low);
  const matchesUranium = /\b(?:uranium\s+(?:sales\s+|mining\s+|fuel\s+)?revenues?|u3o8\s+revenues?|nuclear\s+fuel\s+revenues?)\b/i.test(low);
  const matchesSwu = /\b(?:swu\s+(?:enrichment\s+)?revenues?|enrichment\s+(?:services?\s+)?revenues?|leu\s+revenues?)\b/i.test(low) && !/\b(?:nuclear\s+fuel|uranium)\b/i.test(low);
  const matchesBess = /\b(?:bess\s+(?:storage\s+|project\s+|solutions?\s+)?revenues?|grid\s+(?:battery\s+)?storage\s+revenues?|energy\s+storage\s+revenues?|battery\s+storage\s+revenues?|megapack\s+revenues?|grid\s+solutions?\s+revenues?)\b/i.test(low);
  const matchesOther = /\b(?:other\s+(?:power|energy|services|grid|nuclear)?\s*revenues?|ancillary\s+services\s+revenues?|capacity\s+market\s+revenues?|digital\s+services\s+revenues?)\b/i.test(low);
  const hitCnt = (matchesNuc ? 1 : 0) + (matchesUranium ? 1 : 0) + (matchesSwu ? 1 : 0) + (matchesBess ? 1 : 0) + (matchesOther ? 1 : 0);
  if (hitCnt === 1 && /\b(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const isParentOther = isTotalSub || /^\s*other\s+(?:power|energy|services|grid|nuclear)?\s*revenues?\s*(?:\([^)]*\))?$/i.test(low);
    if (matchesNuc) return { key: "NUC_GEN_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: true, isNucSpecific: true };
    if (matchesUranium) return { key: "URANIUM_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: true, isNucSpecific: true };
    if (matchesSwu) return { key: "SWU_REV", priority: 5, isStrongSignal: true, isNucSpecific: true };
    if (matchesBess) return { key: "BESS_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: true, isNucSpecific: true };
    if (matchesOther) return { key: "OTHER_REV", priority: isParentOther ? 5 : 4, additive: !isParentOther };
  }

  // 8. Cost of Power, Gross Profit, Operating Income, D&A, Adj. EBITDA, CapEx, FCF, Leverage
  if (/\b(?:cost\s+of\s+(?:power|(?:nuclear\s+)?fuel|revenues?|sales|goods\s+sold|generation)|purchased\s+power\s*(?:&|and)\s*fuel|\bcogs\b)\b/i.test(low) && !/%|\b(?:per\s+mwh|\/mwh|margin|ratio|change|growth|yoy)\b/i.test(low)) {
    const isParent = /\b(?:total\s+|cost\s+of\s+(?:power|(?:nuclear\s+)?fuel|revenues?|sales|goods)|\bcogs\b)\b/i.test(low);
    return { key: "COST_OF_POWER", priority: isParent ? 5 : 4, additive: !isParent };
  }
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "GROSS_PROFIT", priority: 4 };
  }
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "GROSS_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 5 };
  }
  if (/\b(?:ebitda\s+adj(?:ustments?)?|mark-?to-?market\s+adj(?:ustments?)?|stock-?based\s+comp(?:ensation)?\s*(?:&|and)\s*other|decommissioning\s+accretion\s+adj)\b/i.test(low) && !/%/.test(low)) {
    const isTotalAdj = /\b(?:total\s+|ebitda\s+adj(?:ustments?)?)\b/i.test(low);
    return { key: "EBITDA_ADJ", priority: isTotalAdj ? 5 : 4, additive: !isTotalAdj };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|coverage|conversion|adjustments?|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:operating\s+(?:income|profit|earnings?)|\bebit\b)\b/i.test(low) && !/%|\/|\b(?:ev|multiple|ebitda|margin|cash\s+flow|cfo|expenses?|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|amortization(?:\s+of\s+nuclear\s+fuel|\s+of\s+intangibles?)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy|accumulated)\b/i.test(low)) {
    const isCombinedDa = /\b(?:total|d\s*&\s*a)\b/i.test(low) || (/\bdepreciation\b/i.test(low) && /\bamort/i.test(low));
    return { key: "DA", priority: isCombinedDa ? 5 : 4, additive: !isCombinedDa };
  }
  if (/\b(?:capex|capital\s+expenditure)\s+(?:intensity|%\s+of\s+rev|ratio)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "CAPEX_INTENSITY_PCT", priority: 4 };
  }
  if (/\b(?:nuclear\s+)?(?:maintenance|refueling|sustaining|outage)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "MAINT_CAPEX", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:growth|uprate|smr|bess|expansion|nuclear\s+fuel)\s+(?:capex|capital\s+expenditures?)\b/i.test(low) && !/%|\b(?:intensity|change|yoy)\b/i.test(low)) {
    return { key: "GROWTH_CAPEX", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) && !/%|\b(?:maintenance|refueling|sustaining|growth|uprate|smr|bess|expansion|intensity|ratio|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_CAPEX", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy|unlevered)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:interest\s+coverage(?:\s+ratio)?|ebitda\s*\/\s*(?:cash\s+)?interest)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "INT_COV", priority: 5 };
  }
  if (/\b(?:(?:cash\s+)?interest\s+expense|net\s+interest\s+expense)\b/i.test(low) && !/%|\/|\b(?:coverage|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "INT_EXP", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:(?:ltm|annualized|pro\s+forma)\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 5 };
  }
  if (/\b(?:unrestricted\s+cash|cash\s+(?:and|&)\s+cash\s+equivalents?|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low) && !/\brestricted\b/i.test(low.replace(/\bunrestricted\b/gi, ""))) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_NUC_ISSUER_OR_TERM_RE =
  /\b(?:constellation\s+energy|vistra\s+corp|vistra\s+nuclear|talen\s+energy|pseg\s+nuclear|edf\s+nuclear|bruce\s+power|cgn\s+power|china\s+national\s+nuclear|cnnp\b|oklo\b|nuscale\s+power|terrapower\b|kairos\s+power|x-?energy\b|cameco\b|kazatomprom\b|centrus\s+energy|bwx\s+technologies|bwxt\b|urenco\b|orano\b|nexgen\s+energy|paladin\s+energy|boss\s+energy|uranium\s+energy\s+corp|energy\s+fuels|denison\s+mines|fluence\s+energy|megapack\b|ge\s+vernova|sungrow\s+power|eos\s+energy|nextera\s+energy\s+resources|nuclear\s+(?:generation|fleet|power|ptc|decommissioning|fuel)|uranium\s+(?:mining|enrichment|u3o8)|swu\s+enrichment|grid\s+battery\s+storage|\bbess\b|small\s+modular\s+reactor|\bsmr\b|hyperscale\s+ppa)\b/i;

const EXPLICIT_NUC_ISSUER_ONLY_RE =
  /\b(?:constellation\s+energy|vistra\s+corp|vistra\s+nuclear|talen\s+energy|pseg\s+nuclear|edf\s+nuclear|bruce\s+power|cgn\s+power|china\s+national\s+nuclear|oklo\b|nuscale\s+power|terrapower\b|kairos\s+power|x-?energy\b|cameco\b|kazatomprom\b|centrus\s+energy|bwx\s+technologies|bwxt\b|urenco\b|orano\b|nexgen\s+energy|paladin\s+energy|boss\s+energy|uranium\s+energy\s+corp|energy\s+fuels|denison\s+mines|fluence\s+energy|ge\s+vernova|sungrow\s+power|eos\s+energy)\b/i;

function detectNucSubsector(bannerText: string, corpus: string): NucSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[NucSubsector, number]> = [
    ["URANIUM_NUCLEAR_FUEL", scoreFor(/\b(?:cameco|kazatomprom|centrus\s+energy|bwx\s+technologies|bwxt|urenco|orano|nexgen|paladin|uranium\s+energy|u3o8|swu\s+enrichment|uranium\s+mining|nuclear\s+fuel)\b/i)],
    ["GRID_STORAGE_BESS_OEM", scoreFor(/\b(?:fluence\s+energy|megapack|ge\s+vernova|sungrow|eos\s+energy|grid\s+battery\s+storage|\bbess\b|energy\s+storage\s+deployed|bess\s+backlog)\b/i)],
    ["NUCLEAR_GENERATION", scoreFor(/\b(?:constellation\s+energy|vistra|talen\s+energy|pseg\s+nuclear|edf\s+nuclear|bruce\s+power|cgn\s+power|oklo|nuscale|terrapower|nuclear\s+(?:generation|fleet|ptc|decommissioning)|capacity\s+factor|ndt\s+fair\s+value)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_NUCLEAR_POWER_INFRA";
}

function isNonNucSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  const cleanBanner = stripPeerBenchmarkText(bannerText).toLowerCase();
  const cleanTitle = stripPeerBenchmarkText(titleText || bannerText).toLowerCase();
  const cleanCorpus = stripPeerBenchmarkText(corpus).toLowerCase();
  const combined = `${cleanBanner} ${cleanCorpus}`;
  const entityPrefix = cleanTitle.replace(/^(?:company|issuer|entity|target)\s*:\s*/i, "").split(/\s*[—–|(\[]\s*|\s+-\s+/)[0]?.trim() ?? cleanTitle;

  const NON_NUC_HARD_PATTERNS = [
    // Regulated T&D Utilities (Pillar 39), Water Utilities (Pillar 87)
    /\b(?:duke\s+energy|southern\s+company|pg&e\b|consolidated\s+edison|coned\b|american\s+electric\s+power|\baep\b|exelon\s+(?:t&d|distribution)|sempra\b|xcel\s+energy|american\s+water|veolia\b|essential\s+utilities|rate\s+base\s+roe|ferc\s+allowed\s+roe)\b/i,
    // Oil & Gas E&P / Refining / Oilfield Services, Coal/Iron/Copper/Gold Mining (RT112-08: require slb ltd/schlumberger, NOT bare "slb" which collides with Sustainability-Linked Bond!)
    /\b(?:exxon\s*mobil|chevron\b|conocophillips|eog\s+resources|marathon\s+petroleum|valero\b|schlumberger|\bslb\s+(?:ltd|n\.?v\.?|oilfield)\b|halliburton\b|baker\s+hughes|bhp\s+group|rio\s+tinto|vale\s+s\.?a\.?|freeport-?mcmoran|newmont\b|barrick\s+gold|barrels\s+of\s+oil|\bboe\/d\b|proven\s+oil\s+reserves?)\b/i,
    // Auto/EV OEMs, Data Center REITs, Clinical Labs, Railcars, Hotels, Cyber, Banks
    /\b(?:ford\s+motor|general\s+motors|rivian\b|lucid\s+motors|equinix\b|digital\s+realty|quest\s+diagnostics|labcorp\b|gatx\b|dp\s+world|marriott\b|crowdstrike\b|jpmorgan\b|cet1\b|revpar\b|teu\s+throughput|requisition\s+volume)\b/i,
  ];
  const PRIMARY_NON_NUC_RE =
    /\b(?:duke\s+energy|southern\s+company|pg&e|consolidated\s+edison|american\s+electric\s+power|sempra|xcel\s+energy|american\s+water|veolia|exxon|chevron|conocophillips|marathon\s+petroleum|valero|schlumberger|halliburton|bhp|rio\s+tinto|vale|freeport|newmont|barrick|ford\s+motor|general\s+motors|rivian|lucid|equinix|digital\s+realty|quest\s+diagnostics|labcorp|gatx|dp\s+world|marriott|crowdstrike|jpmorgan)\b/i;

  const hasPrimaryNucIssuer = EXPLICIT_NUC_ISSUER_ONLY_RE.test(entityPrefix);
  const hasNucIssuer = EXPLICIT_NUC_ISSUER_ONLY_RE.test(cleanBanner);
  const hasNucTerm = EXPLICIT_NUC_ISSUER_OR_TERM_RE.test(cleanBanner);

  if (PRIMARY_NON_NUC_RE.test(entityPrefix) && !hasPrimaryNucIssuer) return true;
  if (NON_NUC_HARD_PATTERNS.some((re) => re.test(cleanBanner)) && !hasPrimaryNucIssuer) return true;
  if (hasNucIssuer || hasNucTerm) return false;
  return NON_NUC_HARD_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(
  entry: RawCellEntry,
  rowUsesPoints: boolean,
  expectedPct?: number,
  rowHasUnambiguousScale = false,
  rowIsDecimalScale = false,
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
  if (rowIsDecimalScale && Math.abs(entry.value) > 0 && Math.abs(entry.value) <= 1.2) return entry.value * 100;
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) > 0 && Math.abs(entry.value) < 1.0) return entry.value * 100;
  return entry.value;
}

function buildRowPctMaps(periods: ParsedSheetTable["periods"]): {
  pointsMap: Map<number, boolean>;
  decimalMap: Map<number, boolean>;
} {
  const rowEntries = new Map<number, RawCellEntry[]>();
  for (const pb of periods) {
    for (const entry of pb.fields.values()) {
      if (!rowEntries.has(entry.rowIndex)) rowEntries.set(entry.rowIndex, []);
      rowEntries.get(entry.rowIndex)!.push(entry);
    }
  }
  const pointsMap = new Map<number, boolean>();
  const decimalMap = new Map<number, boolean>();
  for (const [rIdx, list] of rowEntries.entries()) {
    const rawNums = list.filter((e) => !e.isPercentFmt && !e.fromPctString);
    pointsMap.set(rIdx, rawNums.some((e) => Math.abs(e.value) > 1.2));
    const hasSubOne = rawNums.some((e) => Math.abs(e.value) > 0 && Math.abs(e.value) < 1.0);
    const allInDecRange = rawNums.length > 0 && rawNums.every((e) => Math.abs(e.value) <= 1.2);
    decimalMap.set(rIdx, hasSubOne && allInDecRange);
  }
  return { pointsMap, decimalMap };
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<
      number,
      Map<number, { raw: string; num?: number; isPercentFmt: boolean; ccy?: string; addr: string; err: boolean }>
    >();
    let maxRow = 0;
    let maxCol = 0;
    const allTexts: string[] = [sheet.name];
    let euHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      const col = cell.col;
      const row = cell.row;
      if (row > maxRow) maxRow = row;
      if (col > maxCol) maxCol = col;
      const rawVal = cell.evaluatedValue ?? cell.cachedValue;
      const raw = rawVal === null || rawVal === undefined ? "" : String(rawVal);
      if (raw) {
        allTexts.push(raw);
        if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(raw.trim())) euHits++;
        else if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(raw.trim())) usHits++;
        else if (/^\d+,\d{1,2}%?$/.test(raw.trim()) && usHits === 0) euHits++;
      }
      const isPercentFmt = Boolean(cell.numFmt && /%/.test(cell.numFmt));
      const ccy = detectCurrencyFromNumFmt(cell.numFmt);
      const err = isErrorToken(raw) || cell.staleCheckStatus === "EVAL_ERROR";
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw,
        num: typeof rawVal === "number" && Number.isFinite(rawVal) ? rawVal : undefined,
        isPercentFmt,
        ccy,
        addr,
        err,
      });
    }

    const isEuLocale = euHits > usHits && (euHits >= 2 || usHits === 0);
    const corpus = allTexts.join("\n");

    let periodRow = -1;
    let periodCols: Array<{
      col: number;
      period: string;
      ann: number;
      seq: number;
      seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
      seqStep: number;
      isYtdOrPartial: boolean;
      yearNum?: number;
    }> = [];

    for (let r = 1; r <= Math.min(maxRow, 30); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodCols = [];
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) found.push({ col: c, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial, yearNum: p.yearNum });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        periodRow = r;
      }
    }

    if (periodCols.length === 0) continue;

    const seenP = new Set<string>();
    periodCols = periodCols.filter((pc) => {
      if (seenP.has(pc.period)) return false;
      seenP.add(pc.period);
      return true;
    });

    const preHeaderLines: string[] = [];
    for (let r = 1; r < periodRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const line = [...rm.values()].map((x) => x.raw).filter(Boolean).join(" ");
      if (line) preHeaderLines.push(line);
    }
    const titleText = preHeaderLines.join("\n");
    const preHeaderBanner = preHeaderLines.join(" ");
    const bannerText = `${sheet.name.replace(/[_-]+/g, " ")} ${preHeaderBanner}`.trim();

    if (isNonNucSheet(bannerText, corpus, titleText)) continue;

    const hasMoneyCtxBanner = Boolean(detectCurrencyFromText(preHeaderBanner)) || /\b(?:revenues?|sales|income|ebitda|capex|debt|backlog|financial|aro|trust)\b/i.test(preHeaderBanner);
    const isCountOnlyBanner = /\b(?:mwh|twh|gwh|mw|gw|lbs?|u3o8|swu|capacity|generation|volume|deployments?)\b/i.test(preHeaderBanner) && !hasMoneyCtxBanner;
    const sheetScale = isCountOnlyBanner ? 1 : (detectMoneyScaleFromText(preHeaderBanner) ?? detectMoneyScaleFromText(bannerText) ?? 1);
    const sheetCountInit = isCountOnlyBanner ? (detectCountScaleFromText(preHeaderBanner) ?? 1) : 1;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(preHeaderBanner) || detectCurrencyFromText(bannerText) || detectCurrencyFromText(corpus) || "USD").toUpperCase();

    const firstPeriodCol = Math.min(...periodCols.map((p) => p.col));
    const periodBuckets = periodCols.map((pc) => ({
      ...pc,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: NucAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let currentCountScale = sheetCountInit;
    let strongSignals = 0;
    let nucSpecificSignals = 0;

    for (let r = periodRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const labelParts: string[] = [];
      for (let c = 1; c < firstPeriodCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw?.trim()) labelParts.push(cell.raw.trim());
      }
      const label = labelParts.join(" ").trim();
      if (!label) continue;

      const hasNumericData = periodCols.some((pc) => {
        const cell = rowMap.get(pc.col);
        if (!cell) return false;
        return cell.num !== undefined || cell.err || Boolean(parseNumericToken(cell.raw, isEuLocale));
      });
      if (!hasNumericData) {
        const hasMoneyHint = Boolean(detectCurrencyFromText(label)) || /\b(?:revenues?|sales|cost|ebitda|capex|debt|backlog|financial|aro|trust)\b/i.test(label);
        const isCntHeader = /\b(?:mwh|twh|gwh|mw|gw|lbs?|u3o8|swu|capacity|generation|volumes?|deployments?)\b/i.test(label) && !hasMoneyHint;
        if (isCntHeader) {
          currentCountScale = detectCountScaleFromText(label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentCountScale = 1;
          } else if (
            label.length <= 48 &&
            !/^\s*note\b/i.test(label) &&
            /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|capex|debt|financial\s+summary)\b/i.test(label)
          ) {
            currentSectionScale = sheetScale;
            currentCountScale = sheetCountInit;
          }
        }
        continue;
      }

      const cls = classifyNucRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, isNucSpecific, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;
      if (isNucSpecific) nucSpecificSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: NucAuditRef = { sheet: sheet.name, address: cell.addr, label };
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
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }

    const cleanBanner = stripPeerBenchmarkText(bannerText);
    const hasExplicitIssuer = EXPLICIT_NUC_ISSUER_ONLY_RE.test(cleanBanner);
    const hasExplicitTitle = EXPLICIT_NUC_ISSUER_OR_TERM_RE.test(cleanBanner);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (!hasExplicitIssuer && !hasExplicitTitle && nucSpecificSignals < 2) continue;
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    const bannerOnlyCcy = overrideCurrency || detectCurrencyFromText(preHeaderBanner) || detectCurrencyFromText(bannerText);
    let resolvedCcy = bannerOnlyCcy;
    if (!resolvedCcy) {
      // RT112-12: Check TOTAL_REV + all primary revenue lines (NUC_GEN_REV, URANIUM_REV, SWU_REV, BESS_REV) for numFmt/inline currency!
      for (const pb of periods) {
        const revCcy =
          pb.fields.get("TOTAL_REV")?.ccy ??
          pb.fields.get("NUC_GEN_REV")?.ccy ??
          pb.fields.get("URANIUM_REV")?.ccy ??
          pb.fields.get("SWU_REV")?.ccy ??
          pb.fields.get("BESS_REV")?.ccy;
        if (revCcy) { resolvedCcy = revCcy; break; }
      }
    }
    const finalCurrency = (resolvedCcy || sheetCurrency || "USD").toUpperCase();
    const { pointsMap, decimalMap } = buildRowPctMaps(periods);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: finalCurrency,
      moneyScale: sheetScale,
      subsector: detectNucSubsector(bannerText, corpus),
      rowPctUsesPoints: pointsMap,
      rowDecimalPctMap: decimalMap,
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
  if (!fullText || isNonNucSheet(bannerText, fullText, titleText)) return [];
  const hasBannerNuc = EXPLICIT_NUC_ISSUER_OR_TERM_RE.test(cleanBanner);
  if (!hasBannerNuc && !EXPLICIT_NUC_ISSUER_OR_TERM_RE.test(cleanFull)) return [];

  let moneyScale = 1;
  for (const t of pdfDoc.tables) {
    const tb = `${t.title ?? ""} ${t.bannerText ?? ""}`;
    const hasMoneyCtx = Boolean(detectCurrencyFromText(tb)) || /\b(?:revenues?|sales|income|ebitda|capex|debt|backlog|financial|aro|trust)\b/i.test(tb);
    const isCntOnly = /\b(?:mwh|twh|gwh|mw|gw|lbs?|u3o8|swu|capacity|generation|volumes?|deployments?)\b/i.test(tb) && !hasMoneyCtx;
    if (!isCntOnly) {
      const sc = detectMoneyScaleFromText(tb);
      if (sc !== undefined) { moneyScale = sc; break; }
    }
  }
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, ParsedSheetTable["periods"][number]>();
  let strongSignals = 0;
  let nucSpecificSignals = 0;

  for (let tblIdx = 0; tblIdx < pdfDoc.tables.length; tblIdx++) {
    const tbl = pdfDoc.tables[tblIdx]!;
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const hasTblMoneyCtx = Boolean(detectCurrencyFromText(tblBanner)) || /\b(?:revenues?|sales|income|ebitda|capex|debt|backlog|financial|aro|trust)\b/i.test(tblBanner);
    const isCountOnlyTbl = /\b(?:mwh|twh|gwh|mw|gw|lbs?|u3o8|swu|capacity|generation|volumes?|deployments?)\b/i.test(tblBanner) && !hasTblMoneyCtx;
    const tblScale = isCountOnlyTbl ? moneyScale : (detectMoneyScaleFromText(tblBanner) ?? moneyScale);
    const tblCountInit = isCountOnlyTbl ? (detectCountScaleFromText(tblBanner) ?? 1) : 1;
    const tblCcy = detectCurrencyFromText(tblBanner);
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; yearNum?: number }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial, yearNum: p.yearNum });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;
    let currentSectionScale = tblScale;
    let currentCountScale = tblCountInit;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      if (row.cells.every((c) => !parseNumericToken(c.rawText, pdfDoc.detectedLocale === "EU") && !isErrorToken(c.rawText))) {
        const hasMoneyHint = Boolean(detectCurrencyFromText(row.label)) || /\b(?:revenues?|sales|cost|ebitda|capex|debt|backlog|financial|aro|trust)\b/i.test(row.label);
        const isCntHeader = /\b(?:mwh|twh|gwh|mw|gw|lbs?|u3o8|swu|capacity|generation|volumes?|deployments?)\b/i.test(row.label) && !hasMoneyHint;
        if (isCntHeader) currentCountScale = detectCountScaleFromText(row.label) ?? 1;
        else {
          const sc = detectMoneyScaleFromText(row.label);
          if (sc !== undefined) { currentSectionScale = sc; currentCountScale = 1; }
        }
        continue;
      }
      const cls = classifyNucRow(row.label);
      if (!cls) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.isNucSpecific) nucSpecificSignals++;
      const rowScaleOverride = detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentCountScale);

      for (const dc of detectedCols) {
        const ci = dc.idx - headerOffset;
        if (ci < 0 || ci >= row.cells.length) continue;
        const cell = row.cells[ci]!;
        const ref: NucAuditRef = { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${ri + 1}C${ci + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, {
            period: dc.period,
            ann: dc.ann,
            seq: dc.seq,
            seriesKey: dc.seriesKey,
            seqStep: dc.seqStep,
            isYtdOrPartial: dc.isYtdOrPartial,
            yearNum: dc.yearNum,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cell.rawText)) {
          pb.formulaErrors.push({ label: row.label, raw: cell.rawText, ref });
          continue;
        }
        const parsed = parseNumericToken(cell.rawText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        let val = parsed.value;
        if (cls.negateIfPositive && val > 0) val = -val;
        const ccy = parsed.ccy || detectCurrencyFromText(row.label) || tblCcy;
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: parsed.hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: tblIdx * 100_000 + (ri + 1), // RT112-03: Qualify PDF rowIndex by table index so Table 1 row 3 & Table 2 row 3 never collide!
          rawText: cell.rawText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label: row.label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  const maxMatchedPdf = Math.max(0, ...periods.map((p) => p.fields.size));
  if (periods.length === 0 || (strongSignals < 2 && !(hasBannerNuc && maxMatchedPdf >= 2)) || (!hasBannerNuc && nucSpecificSignals < 2)) return [];

  const { pointsMap, decimalMap } = buildRowPctMaps(periods);
  return [
    {
      sheetName: pdfDoc.fileName || "PDF Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectNucSubsector(bannerText, fullText),
      rowPctUsesPoints: pointsMap,
      rowDecimalPctMap: decimalMap,
      periods,
    },
  ];
}

export function runNuclearPowerStorageAudit(
  input: NucAuditInput,
  options: NucAuditOptions = {},
): NucAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "nuclear_power_storage.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const safeMat =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : undefined;

  // RT112-10: Fall back to companion pdfDoc when xlsxModel yields 0 nuclear/power tables!
  const xlsxTables = input.xlsxModel ? parseXlsxSheets(input.xlsxModel, options.currency) : [];
  const tables = xlsxTables.length > 0 ? xlsxTables : input.pdfDoc ? parsePdfFallback(input.pdfDoc, options.currency) : [];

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
        currency: (options.currency || "USD").toUpperCase(),
        subsector: "GENERAL_NUCLEAR_POWER_INFRA",
        subsectorLabel: formatNucSubsectorLabel("GENERAL_NUCLEAR_POWER_INFRA"),
      },
      schedule: [],
      checks: [],
      warnings: ["No Nuclear Generation, Uranium/SWU Fuel Cycle, Grid BESS or Hyperscale Power Infrastructure schedule detected."],
    };
  }

  const checks: NucAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: NucPeriodSchedule[] = [];
  let checkSeq = 1;

  // RT112-13: Precision-aware money tolerance — never allow a 600M blind spot on fractional "in billions" filings!
  const moneyTol = (scale: number, mag: number, hasFrac = false) => {
    if (safeMat === 0) return Math.max(1e-6, Math.abs(mag) * 1e-9);
    const scaleBand = hasFrac && scale >= 1e6 ? scale * 0.06 : scale >= 1e9 ? scale * 0.06 : scale * 0.6;
    return Math.max(safeMat ?? 0, scaleBand, Math.abs(mag) * 0.002, 1.0);
  };
  const pctTol = () => (safeMat === 0 ? 1e-4 : 0.25);
  const ratioTol = () => (safeMat === 0 ? 1e-4 : 0.04);
  const rateTol = (mag: number) => (safeMat === 0 ? 1e-4 : Math.max(0.15, Math.abs(mag) * 0.003));
  const cntTol = (mag: number) => (safeMat === 0 ? 1e-6 : Math.max(1.0, Math.abs(mag) * 0.0015));

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sub = tbl.subsector;
    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const carryList: Array<{ period: string; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; begBacklog?: number; endBacklog?: number; begRef?: NucAuditRef; endRef?: NucAuditRef }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const pushCheck = (c: Omit<NucAuditCheck, "id" | "currency">) => {
        checks.push({ id: `NUC-${checkSeq++}`, currency: ccy, ...c });
      };
      const refsOf = (...keys: FieldKey[]): NucAuditRef[] => {
        const out: NucAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (!e) continue;
          if (e.sourceRefs && e.sourceRefs.length > 0) out.push(...e.sourceRefs);
          else out.push(e.ref);
        }
        return out;
      };
      const getMoney = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        return e.hasInlineMult ? e.value : e.value * (e.rowScaleOverride ?? tbl.moneyScale);
      };
      const getCount = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        return e.hasInlineMult ? e.value : e.value * (e.rowScaleOverride ?? 1);
      };
      const getUnit = (k: FieldKey): number | undefined => f.get(k)?.value;
      const getPct = (k: FieldKey, expectedPct?: number): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const usesPts = tbl.rowPctUsesPoints.get(e.rowIndex) ?? false;
        const isDec = tbl.rowDecimalPctMap.get(e.rowIndex) ?? false;
        // RT112-03: Only usesPts (>1.2) is unambiguous; small raw numbers in [0, 1.2] allow expectedPct disambiguation!
        return normalizePct(e, usesPts, expectedPct, usesPts, isDec);
      };
      const periodHasFracMoney = [...f.entries()].some(
        ([k, e]) => !NON_MONEY_KEYS.has(k) && !e.hasInlineMult && Math.abs(e.value - Math.round(e.value)) > 1e-6,
      );

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "NUC_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Formula / Currency Error in ${fe.label} (${pb.period})`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} contains ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      const moneyEntries = [...f.entries()].filter(([k, e]) => !NON_MONEY_KEYS.has(k) && e.ccy);
      const distinctCcys = new Set(moneyEntries.map(([, e]) => e.ccy!.toUpperCase()));
      if (distinctCcys.size > 1) {
        pushCheck({
          kind: "NUC_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Mixed Monetary Currencies (${[...distinctCcys].join(" vs ")}) in ${pb.period}`,
          detail: `Detected conflicting currencies across monetary rows in ${pb.period}.`,
          refs: moneyEntries.map(([, e]) => e.ref),
        });
      }

      const nuclearGenRev = getMoney("NUC_GEN_REV");
      const uraniumFuelRev = getMoney("URANIUM_REV");
      const swuEnrichmentRev = getMoney("SWU_REV");
      const bessStorageRev = getMoney("BESS_REV");
      const otherPowerRev = getMoney("OTHER_REV");
      const totalRevenue = getMoney("TOTAL_REV");
      const revBasis = totalRevenue ?? nuclearGenRev ?? uraniumFuelRev ?? swuEnrichmentRev ?? bessStorageRev;

      const installedCapacityMw = getCount("INSTALLED_MW");
      const netGenerationMwh = getCount("NET_GEN_MWH");
      const isLeapYear = pb.yearNum !== undefined && ((pb.yearNum % 4 === 0 && pb.yearNum % 100 !== 0) || pb.yearNum % 400 === 0);
      const annualHours = isLeapYear ? 8784 : 8760;
      const periodHours = annualHours / pb.ann;
      const expCapFactor =
        installedCapacityMw !== undefined && installedCapacityMw > 0 && netGenerationMwh !== undefined
          ? (netGenerationMwh / (installedCapacityMw * periodHours)) * 100
          : undefined;
      const capacityFactorPct = getPct("CAP_FACTOR_PCT", expCapFactor);
      const realizedPowerPricePerMwh = getUnit("REALIZED_MWH_PRICE");
      const ptcZecCredits = getMoney("PTC_ZEC_CREDITS");

      const uraniumVolumeLbs = getCount("URANIUM_LBS");
      const realizedUraniumPricePerLb = getUnit("URANIUM_PRICE_LB");
      const swuVolume = getCount("SWU_VOL");
      const realizedSwuPrice = getUnit("SWU_PRICE");

      const bessDeployedGwh = getCount("BESS_GWH");
      const bessPricePerKwh = getUnit("BESS_PRICE_KWH");
      const begBacklog = getMoney("BEG_BACKLOG");
      const newOrders = getMoney("NEW_ORDERS");
      const endBacklog = getMoney("END_BACKLOG");
      const bookToBillRatio = getUnit("BOOK_TO_BILL");

      const fuelCostPerMwh = getUnit("FUEL_COST_MWH");
      const omCostPerMwh = getUnit("OM_COST_MWH");
      const totalGenCostPerMwh = getUnit("TOTAL_COST_MWH");
      const directGenCost = getMoney("DIRECT_GEN_COST");

      const costOfPowerFuel = getMoney("COST_OF_POWER");
      const grossProfit = getMoney("GROSS_PROFIT");
      const operatingIncome = getMoney("OP_INCOME");
      const depreciationAmort = getMoney("DA");
      const ebitdaAdj = getMoney("EBITDA_ADJ");
      const adjEbitda = getMoney("ADJ_EBITDA");

      const maintRefuelCapex = getMoney("MAINT_CAPEX");
      const growthBessCapex = getMoney("GROWTH_CAPEX");
      const totalCapex = getMoney("TOTAL_CAPEX");
      const operatingCashFlow = getMoney("CFO");
      const freeCashFlow = getMoney("FCF");

      const ndtFairValue = getMoney("NDT_FAIR_VALUE");
      const aroLiability = getMoney("ARO_LIABILITY");
      const expNdtCov = ndtFairValue !== undefined && aroLiability !== undefined && aroLiability > 0 ? (ndtFairValue / aroLiability) * 100 : undefined;
      const ndtCoveragePct = getPct("NDT_COVERAGE_PCT", expNdtCov);
      const netUnderfundedAro = getMoney("NET_UNDERFUNDED_ARO");

      const contractedPpaMixPct = getPct("CONTRACTED_MIX_PCT");
      const merchantSpotMixPct = getPct("MERCHANT_MIX_PCT");

      const interestExpense = getMoney("INT_EXP");
      const interestCoverage = getUnit("INT_COV");
      const totalDebt = getMoney("TOTAL_DEBT");
      const unrestrictedCash = getMoney("CASH");
      const netDebt = getMoney("NET_DEBT");
      const netDebtToEbitda = getUnit("NET_DEBT_EBITDA");

      const expCoreRev = (nuclearGenRev ?? 0) + (uraniumFuelRev ?? 0) + (swuEnrichmentRev ?? 0) + (bessStorageRev ?? 0);
      const coreNuclearPowerMixPct = getPct(
        "CORE_MIX_PCT",
        revBasis && revBasis > 0 && expCoreRev > 0 ? (expCoreRev / revBasis) * 100 : undefined,
      );
      const grossMarginPct = getPct(
        "GROSS_MARGIN_PCT",
        revBasis && revBasis > 0 && grossProfit !== undefined ? (grossProfit / revBasis) * 100 : undefined,
      );
      const adjEbitdaMarginPct = getPct(
        "ADJ_EBITDA_MARGIN_PCT",
        revBasis && revBasis > 0 && adjEbitda !== undefined ? (adjEbitda / revBasis) * 100 : undefined,
      );
      const capexIntensityPct = getPct(
        "CAPEX_INTENSITY_PCT",
        revBasis && revBasis > 0 && totalCapex !== undefined ? (Math.abs(totalCapex) / revBasis) * 100 : undefined,
      );
      const fcfConversionPct = getPct(
        "FCF_CONV_PCT",
        adjEbitda && adjEbitda > 0 && freeCashFlow !== undefined ? (freeCashFlow / adjEbitda) * 100 : undefined,
      );

      // Domain Guards
      const domainChecks: Array<[string, number | undefined, FieldKey, string, boolean]> = [
        ["Installed Capacity (MW)", installedCapacityMw, "INSTALLED_MW", "must be > 0", true],
        ["Net Generation (MWh)", netGenerationMwh, "NET_GEN_MWH", "must be >= 0", false],
        ["Capacity Factor %", capacityFactorPct, "CAP_FACTOR_PCT", "must be within 0%..105%", false],
        ["Realized Power Price ($/MWh)", realizedPowerPricePerMwh, "REALIZED_MWH_PRICE", "must be >= 0", false],
        ["Uranium Volume (lbs)", uraniumVolumeLbs, "URANIUM_LBS", "must be >= 0", false],
        ["BESS Deployed (GWh)", bessDeployedGwh, "BESS_GWH", "must be >= 0", false],
        ["Ending Backlog", endBacklog, "END_BACKLOG", "must be >= 0", false],
        ["NDT Fair Value", ndtFairValue, "NDT_FAIR_VALUE", "must be >= 0", false],
        ["ARO Liability", aroLiability, "ARO_LIABILITY", "must be >= 0", false],
      ];
      for (const [nm, val, k, msg, strictPos] of domainChecks) {
        if (val === undefined) continue;
        const bad =
          k === "CAP_FACTOR_PCT"
            ? val < 0 || val > 105
            : strictPos
              ? val <= 0
              : val < 0;
        if (bad) {
          pushCheck({
            kind: "NUC_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `Invalid ${nm} (${pb.period})`,
            detail: `${nm} (${fmtNum(val)}) ${msg}.`,
            actualValue: val,
            unit: PCT_KEYS.has(k) ? "PCT" : COUNT_KEYS.has(k) ? "COUNT" : "MONEY",
            refs: refsOf(k),
          });
        }
      }

      // Proof 1: Revenue Mix
      const revParts = [nuclearGenRev, uraniumFuelRev, swuEnrichmentRev, bessStorageRev, otherPowerRev].filter((v): v is number => v !== undefined);
      if (totalRevenue !== undefined && revParts.length >= 2) {
        const expected = revParts.reduce((a, b) => a + b, 0);
        const variance = totalRevenue - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expected)));
        pushCheck({
          kind: "NUC_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Power & Nuclear Revenue Mix Tie (${pb.period})`,
          detail: `Sum of segments = ${formatNucMoney(expected, ccy)} vs Reported Total Revenue ${formatNucMoney(totalRevenue, ccy)}.`,
          expectedValue: expected,
          actualValue: totalRevenue,
          variance,
          unit: "MONEY",
          refs: refsOf("NUC_GEN_REV", "URANIUM_REV", "SWU_REV", "BESS_REV", "OTHER_REV", "TOTAL_REV"),
        });
      }
      if (coreNuclearPowerMixPct !== undefined && revBasis && revBasis > 0 && expCoreRev > 0) {
        const expMix = (expCoreRev / revBasis) * 100;
        const variance = coreNuclearPowerMixPct - expMix;
        const ok = Math.abs(variance) <= pctTol();
        pushCheck({
          kind: "NUC_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Core Nuclear & Power Mix % Tie (${pb.period})`,
          detail: `Core Power Revenue ÷ Total Revenue = ${expMix.toFixed(2)}% vs Reported ${coreNuclearPowerMixPct.toFixed(2)}%.`,
          expectedValue: expMix,
          actualValue: coreNuclearPowerMixPct,
          variance,
          unit: "PCT",
          refs: refsOf("NUC_GEN_REV", "URANIUM_REV", "SWU_REV", "BESS_REV", "TOTAL_REV", "CORE_MIX_PCT"),
        });
      }

      // Proof 2: Nuclear Fleet Capacity Factor × Hours -> Net Generation (MWh) & Generation × Price + PTC/ZEC = Nuclear Gen Rev
      if (installedCapacityMw !== undefined && installedCapacityMw > 0 && capacityFactorPct !== undefined && netGenerationMwh !== undefined) {
        // RT112-05: Always report the exact hours multiplier used; warn if a leap year uses 365-day (8,760h) convention instead of 8,784h!
        const stdHours = 8760 / pb.ann;
        const expMwhExact = installedCapacityMw * periodHours * (capacityFactorPct / 100);
        const expMwhStd = installedCapacityMw * stdHours * (capacityFactorPct / 100);
        const tolExact = cntTol(Math.max(netGenerationMwh, expMwhExact));
        const tolStd = cntTol(Math.max(netGenerationMwh, expMwhStd));
        const okExact = Math.abs(netGenerationMwh - expMwhExact) <= tolExact;
        const used365InLeap = !okExact && isLeapYear && Math.abs(netGenerationMwh - expMwhStd) <= tolStd;
        const usedHours = used365InLeap ? stdHours : periodHours;
        const expMwh = used365InLeap ? expMwhStd : expMwhExact;
        const variance = netGenerationMwh - expMwh;
        pushCheck({
          kind: "NUC_FLEET_GEN_PROOF",
          status: okExact ? "PASS" : used365InLeap ? "WARNING" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: used365InLeap
            ? `Nuclear Fleet Capacity Factor → Net Generation (365-Day Convention in Leap Year ${pb.period})`
            : `Nuclear Fleet Capacity Factor → Net Generation (${pb.period})`,
          detail: `${fmtNum(installedCapacityMw, 0)} MW × ${fmtNum(usedHours, 0)} hrs × ${capacityFactorPct.toFixed(2)}% = ${fmtNum(expMwh, 0)} MWh vs Reported ${fmtNum(netGenerationMwh, 0)} MWh${used365InLeap ? ` (leap year ${pb.period} has ${fmtNum(periodHours, 0)} hrs -> ${fmtNum(expMwhExact, 0)} MWh)` : ""}.`,
          expectedValue: expMwhExact,
          actualValue: netGenerationMwh,
          variance: netGenerationMwh - expMwhExact,
          unit: "COUNT",
          refs: refsOf("INSTALLED_MW", "CAP_FACTOR_PCT", "NET_GEN_MWH"),
        });
      }
      const genRevTarget = nuclearGenRev ?? (sub === "NUCLEAR_GENERATION" ? totalRevenue : undefined);
      if (netGenerationMwh !== undefined && realizedPowerPricePerMwh !== undefined && genRevTarget !== undefined) {
        const baseExp = netGenerationMwh * realizedPowerPricePerMwh;
        const withCreditsExp = baseExp + (ptcZecCredits ?? 0);
        const expected = ptcZecCredits !== undefined ? withCreditsExp : baseExp;
        const variance = genRevTarget - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(genRevTarget), Math.abs(expected)));
        pushCheck({
          kind: "NUC_FLEET_GEN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Net Generation × Realized $/MWh${ptcZecCredits !== undefined ? " + PTC/ZEC" : ""} Tie (${pb.period})`,
          detail: `${fmtNum(netGenerationMwh, 0)} MWh × ${formatNucCurrencySymbol(ccy)}${realizedPowerPricePerMwh.toFixed(2)}/MWh${ptcZecCredits !== undefined ? ` + ${formatNucMoney(ptcZecCredits, ccy)}` : ""} = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(genRevTarget, ccy)}.`,
          expectedValue: expected,
          actualValue: genRevTarget,
          variance,
          unit: "MONEY",
          refs: refsOf("NET_GEN_MWH", "REALIZED_MWH_PRICE", "PTC_ZEC_CREDITS", nuclearGenRev !== undefined ? "NUC_GEN_REV" : "TOTAL_REV"),
        });
      }

      // Proof 3: Uranium (lbs × $/lb) & SWU Enrichment (SWU × $/SWU)
      const uRevTarget = uraniumFuelRev ?? (sub === "URANIUM_NUCLEAR_FUEL" && swuEnrichmentRev === undefined ? totalRevenue : undefined);
      if (uraniumVolumeLbs !== undefined && realizedUraniumPricePerLb !== undefined && uRevTarget !== undefined) {
        const expected = uraniumVolumeLbs * realizedUraniumPricePerLb;
        const variance = uRevTarget - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(uRevTarget), Math.abs(expected)));
        pushCheck({
          kind: "NUC_FUEL_SWU_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Uranium U3O8 Volume × Realized $/lb Tie (${pb.period})`,
          detail: `${fmtNum(uraniumVolumeLbs, 0)} lbs × ${formatNucCurrencySymbol(ccy)}${realizedUraniumPricePerLb.toFixed(2)}/lb = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(uRevTarget, ccy)}.`,
          expectedValue: expected,
          actualValue: uRevTarget,
          variance,
          unit: "MONEY",
          refs: refsOf("URANIUM_LBS", "URANIUM_PRICE_LB", uraniumFuelRev !== undefined ? "URANIUM_REV" : "TOTAL_REV"),
        });
      }
      if (swuVolume !== undefined && realizedSwuPrice !== undefined && swuEnrichmentRev !== undefined) {
        const expected = swuVolume * realizedSwuPrice;
        const variance = swuEnrichmentRev - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(swuEnrichmentRev), Math.abs(expected)));
        pushCheck({
          kind: "NUC_FUEL_SWU_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `SWU Enrichment Volume × Realized $/SWU Tie (${pb.period})`,
          detail: `${fmtNum(swuVolume, 0)} SWU × ${formatNucCurrencySymbol(ccy)}${realizedSwuPrice.toFixed(2)}/SWU = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(swuEnrichmentRev, ccy)}.`,
          expectedValue: expected,
          actualValue: swuEnrichmentRev,
          variance,
          unit: "MONEY",
          refs: refsOf("SWU_VOL", "SWU_PRICE", "SWU_REV"),
        });
      }

      // Proof 4: Grid BESS GWh × $/kWh & Backlog Rollforward + Book-to-Bill
      const bessRevTarget = bessStorageRev ?? (sub === "GRID_STORAGE_BESS_OEM" ? totalRevenue : undefined);
      if (bessDeployedGwh !== undefined && bessPricePerKwh !== undefined && bessRevTarget !== undefined) {
        // 1 GWh = 1,000,000 kWh
        const expected = bessDeployedGwh * 1e6 * bessPricePerKwh;
        const variance = bessRevTarget - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(bessRevTarget), Math.abs(expected)));
        pushCheck({
          kind: "NUC_BESS_BACKLOG_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Grid BESS Deployed (GWh) × $/kWh Tie (${pb.period})`,
          detail: `${bessDeployedGwh.toFixed(2)} GWh × ${formatNucCurrencySymbol(ccy)}${bessPricePerKwh.toFixed(2)}/kWh = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(bessRevTarget, ccy)}.`,
          expectedValue: expected,
          actualValue: bessRevTarget,
          variance,
          unit: "MONEY",
          refs: refsOf("BESS_GWH", "BESS_PRICE_KWH", bessStorageRev !== undefined ? "BESS_REV" : "TOTAL_REV"),
        });
      }
      // RT112-04: On hybrid nuclear+BESS companies, only bind backlog to bessStorageRev when backlog/order labels explicitly name BESS/storage (or subsector is BESS OEM)!
      const backlogLabels = `${f.get("BEG_BACKLOG")?.ref.label ?? ""} ${f.get("NEW_ORDERS")?.ref.label ?? ""} ${f.get("END_BACKLOG")?.ref.label ?? ""}`;
      const isBessSpecificBacklog =
        sub === "GRID_STORAGE_BESS_OEM" || /\b(?:bess|battery|storage|megapack)\b/i.test(backlogLabels);
      const backlogRevBasis = isBessSpecificBacklog ? (bessStorageRev ?? totalRevenue) : (totalRevenue ?? bessStorageRev);
      const backlogRevKey: FieldKey = isBessSpecificBacklog && bessStorageRev !== undefined ? "BESS_REV" : "TOTAL_REV";
      if (begBacklog !== undefined && newOrders !== undefined && backlogRevBasis !== undefined && endBacklog !== undefined) {
        const expected = begBacklog + newOrders - backlogRevBasis;
        const variance = endBacklog - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expected)), periodHasFracMoney);
        pushCheck({
          kind: "NUC_BESS_BACKLOG_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `BESS / Power Backlog Rollforward (${pb.period})`,
          detail: `Beg ${formatNucMoney(begBacklog, ccy)} + Orders ${formatNucMoney(newOrders, ccy)} − Rev ${formatNucMoney(backlogRevBasis, ccy)} = ${formatNucMoney(expected, ccy)} vs End ${formatNucMoney(endBacklog, ccy)}.`,
          expectedValue: expected,
          actualValue: endBacklog,
          variance,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "NEW_ORDERS", backlogRevKey, "END_BACKLOG"),
        });
      }
      if (bookToBillRatio !== undefined && newOrders !== undefined && backlogRevBasis && backlogRevBasis > 0) {
        const expected = newOrders / backlogRevBasis;
        const variance = bookToBillRatio - expected;
        const ok = Math.abs(variance) <= ratioTol();
        pushCheck({
          kind: "NUC_BESS_BACKLOG_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Book-to-Bill Ratio Tie (${pb.period})`,
          detail: `New Orders ÷ Revenue = ${expected.toFixed(2)}× vs Reported ${bookToBillRatio.toFixed(2)}×.`,
          expectedValue: expected,
          actualValue: bookToBillRatio,
          variance,
          unit: "RATIO",
          refs: refsOf("NEW_ORDERS", backlogRevKey, "BOOK_TO_BILL"),
        });
      }

      carryList.push({
        period: pb.period,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        begBacklog,
        endBacklog,
        begRef: f.get("BEG_BACKLOG")?.ref,
        endRef: f.get("END_BACKLOG")?.ref,
      });

      // Proof 6: Nuclear Fuel $/MWh + Non-Fuel O&M $/MWh = Total Generation Cost $/MWh; MWh × Unit Cost = Direct Gen Cost
      if (fuelCostPerMwh !== undefined && omCostPerMwh !== undefined && totalGenCostPerMwh !== undefined) {
        const expected = fuelCostPerMwh + omCostPerMwh;
        const variance = totalGenCostPerMwh - expected;
        const ok = Math.abs(variance) <= rateTol(Math.max(Math.abs(totalGenCostPerMwh), Math.abs(expected)));
        pushCheck({
          kind: "NUC_UNIT_COST_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Nuclear Fuel + O&M Unit Cost ($/MWh) Tie (${pb.period})`,
          detail: `Fuel ${formatNucCurrencySymbol(ccy)}${fuelCostPerMwh.toFixed(2)} + O&M ${formatNucCurrencySymbol(ccy)}${omCostPerMwh.toFixed(2)} = ${formatNucCurrencySymbol(ccy)}${expected.toFixed(2)}/MWh vs Reported ${formatNucCurrencySymbol(ccy)}${totalGenCostPerMwh.toFixed(2)}/MWh.`,
          expectedValue: expected,
          actualValue: totalGenCostPerMwh,
          variance,
          unit: "RATE",
          refs: refsOf("FUEL_COST_MWH", "OM_COST_MWH", "TOTAL_COST_MWH"),
        });
      }
      if (netGenerationMwh !== undefined && totalGenCostPerMwh !== undefined && directGenCost !== undefined) {
        const expected = netGenerationMwh * totalGenCostPerMwh;
        const variance = directGenCost - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(directGenCost), Math.abs(expected)));
        pushCheck({
          kind: "NUC_UNIT_COST_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Direct Generation Cost = MWh × $/MWh (${pb.period})`,
          detail: `${fmtNum(netGenerationMwh, 0)} MWh × ${formatNucCurrencySymbol(ccy)}${totalGenCostPerMwh.toFixed(2)}/MWh = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(directGenCost, ccy)}.`,
          expectedValue: expected,
          actualValue: directGenCost,
          variance,
          unit: "MONEY",
          refs: refsOf("NET_GEN_MWH", "TOTAL_COST_MWH", "DIRECT_GEN_COST"),
        });
      }

      // Proof 7: Gross Profit & Gross Margin %
      if (revBasis !== undefined && costOfPowerFuel !== undefined && grossProfit !== undefined) {
        const expected = revBasis - Math.abs(costOfPowerFuel);
        const variance = grossProfit - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expected)));
        pushCheck({
          kind: "NUC_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Gross Profit Tie (${pb.period})`,
          detail: `Revenue ${formatNucMoney(revBasis, ccy)} − Cost of Power & Fuel ${formatNucMoney(Math.abs(costOfPowerFuel), ccy)} = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(grossProfit, ccy)}.`,
          expectedValue: expected,
          actualValue: grossProfit,
          variance,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COST_OF_POWER", "GROSS_PROFIT"),
        });
      }
      if (grossMarginPct !== undefined && revBasis && revBasis > 0 && grossProfit !== undefined) {
        const expected = (grossProfit / revBasis) * 100;
        const variance = grossMarginPct - expected;
        const ok = Math.abs(variance) <= pctTol();
        pushCheck({
          kind: "NUC_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Gross Margin % Tie (${pb.period})`,
          detail: `Gross Profit ÷ Revenue = ${expected.toFixed(2)}% vs Reported ${grossMarginPct.toFixed(2)}%.`,
          expectedValue: expected,
          actualValue: grossMarginPct,
          variance,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // Proof 8: Adj. EBITDA Bridge & Margin %
      if (operatingIncome !== undefined && depreciationAmort !== undefined && adjEbitda !== undefined) {
        const expected = operatingIncome + Math.abs(depreciationAmort) + (ebitdaAdj ?? 0);
        const variance = adjEbitda - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expected)));
        pushCheck({
          kind: "NUC_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Adj. EBITDA Bridge Tie (${pb.period})`,
          detail: `EBIT ${formatNucMoney(operatingIncome, ccy)} + D&A ${formatNucMoney(Math.abs(depreciationAmort), ccy)}${ebitdaAdj !== undefined ? ` + Adj ${formatNucMoney(ebitdaAdj, ccy)}` : ""} = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(adjEbitda, ccy)}.`,
          expectedValue: expected,
          actualValue: adjEbitda,
          variance,
          unit: "MONEY",
          refs: refsOf("OP_INCOME", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }
      if (adjEbitdaMarginPct !== undefined && revBasis && revBasis > 0 && adjEbitda !== undefined) {
        const expected = (adjEbitda / revBasis) * 100;
        const variance = adjEbitdaMarginPct - expected;
        const ok = Math.abs(variance) <= pctTol();
        pushCheck({
          kind: "NUC_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Adj. EBITDA Margin % Tie (${pb.period})`,
          detail: `Adj. EBITDA ÷ Revenue = ${expected.toFixed(2)}% vs Reported ${adjEbitdaMarginPct.toFixed(2)}%.`,
          expectedValue: expected,
          actualValue: adjEbitdaMarginPct,
          variance,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // Proof 9: CapEx Split & Intensity
      if (maintRefuelCapex !== undefined && growthBessCapex !== undefined && totalCapex !== undefined) {
        const expected = Math.abs(maintRefuelCapex) + Math.abs(growthBessCapex);
        const actual = Math.abs(totalCapex);
        const variance = actual - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(actual, expected));
        pushCheck({
          kind: "NUC_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Maintenance + Growth CapEx Split (${pb.period})`,
          detail: `Maint/Refuel ${formatNucMoney(Math.abs(maintRefuelCapex), ccy)} + Growth/BESS ${formatNucMoney(Math.abs(growthBessCapex), ccy)} = ${formatNucMoney(expected, ccy)} vs Total ${formatNucMoney(actual, ccy)}.`,
          expectedValue: expected,
          actualValue: actual,
          variance,
          unit: "MONEY",
          refs: refsOf("MAINT_CAPEX", "GROWTH_CAPEX", "TOTAL_CAPEX"),
        });
      }
      if (capexIntensityPct !== undefined && revBasis && revBasis > 0 && totalCapex !== undefined) {
        const expected = (Math.abs(totalCapex) / revBasis) * 100;
        const variance = capexIntensityPct - expected;
        const ok = Math.abs(variance) <= pctTol();
        pushCheck({
          kind: "NUC_CAPEX_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `CapEx Intensity % Tie (${pb.period})`,
          detail: `Total CapEx ÷ Revenue = ${expected.toFixed(2)}% vs Reported ${capexIntensityPct.toFixed(2)}%.`,
          expectedValue: expected,
          actualValue: capexIntensityPct,
          variance,
          unit: "PCT",
          refs: refsOf("TOTAL_CAPEX", "TOTAL_REV", "CAPEX_INTENSITY_PCT"),
        });
      }

      // Proof 10: FCF & FCF Conversion %
      if (operatingCashFlow !== undefined && totalCapex !== undefined && freeCashFlow !== undefined) {
        const expected = operatingCashFlow - Math.abs(totalCapex);
        const variance = freeCashFlow - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expected)));
        pushCheck({
          kind: "NUC_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Free Cash Flow Bridge (${pb.period})`,
          detail: `CFO ${formatNucMoney(operatingCashFlow, ccy)} − CapEx ${formatNucMoney(Math.abs(totalCapex), ccy)} = ${formatNucMoney(expected, ccy)} vs Reported FCF ${formatNucMoney(freeCashFlow, ccy)}.`,
          expectedValue: expected,
          actualValue: freeCashFlow,
          variance,
          unit: "MONEY",
          refs: refsOf("CFO", "TOTAL_CAPEX", "FCF"),
        });
      }
      if (fcfConversionPct !== undefined && adjEbitda && adjEbitda > 0 && freeCashFlow !== undefined) {
        const expected = (freeCashFlow / adjEbitda) * 100;
        const variance = fcfConversionPct - expected;
        const ok = Math.abs(variance) <= pctTol();
        pushCheck({
          kind: "NUC_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `FCF Conversion % Tie (${pb.period})`,
          detail: `FCF ÷ Adj. EBITDA = ${expected.toFixed(2)}% vs Reported ${fcfConversionPct.toFixed(2)}%.`,
          expectedValue: expected,
          actualValue: fcfConversionPct,
          variance,
          unit: "PCT",
          refs: refsOf("FCF", "ADJ_EBITDA", "FCF_CONV_PCT"),
        });
      }

      // Proof 11: Nuclear Decommissioning Trust (NDT) / ARO Coverage & Net Underfunded ARO
      if (ndtFairValue !== undefined && aroLiability !== undefined && aroLiability > 0 && ndtCoveragePct !== undefined) {
        const expected = (ndtFairValue / aroLiability) * 100;
        const variance = ndtCoveragePct - expected;
        const ok = Math.abs(variance) <= pctTol();
        pushCheck({
          kind: "NUC_ARO_TRUST_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Nuclear Decommissioning Trust / ARO Coverage % (${pb.period})`,
          detail: `NDT ${formatNucMoney(ndtFairValue, ccy)} ÷ ARO ${formatNucMoney(aroLiability, ccy)} = ${expected.toFixed(2)}% vs Reported ${ndtCoveragePct.toFixed(2)}%.`,
          expectedValue: expected,
          actualValue: ndtCoveragePct,
          variance,
          unit: "PCT",
          refs: refsOf("NDT_FAIR_VALUE", "ARO_LIABILITY", "NDT_COVERAGE_PCT"),
        });
      }
      if (ndtFairValue !== undefined && aroLiability !== undefined && netUnderfundedAro !== undefined) {
        const expected = Math.max(0, aroLiability - ndtFairValue);
        const variance = netUnderfundedAro - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(netUnderfundedAro), expected));
        pushCheck({
          kind: "NUC_ARO_TRUST_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Net Underfunded Decommissioning ARO (${pb.period})`,
          detail: `Max(0, ARO ${formatNucMoney(aroLiability, ccy)} − NDT ${formatNucMoney(ndtFairValue, ccy)}) = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(netUnderfundedAro, ccy)}.`,
          expectedValue: expected,
          actualValue: netUnderfundedAro,
          variance,
          unit: "MONEY",
          refs: refsOf("ARO_LIABILITY", "NDT_FAIR_VALUE", "NET_UNDERFUNDED_ARO"),
        });
      }

      // Proof 12: Contracted / Hyperscale PPA Mix + Merchant Mix = 100%
      if (contractedPpaMixPct !== undefined && merchantSpotMixPct !== undefined) {
        const actualSum = contractedPpaMixPct + merchantSpotMixPct;
        const variance = actualSum - 100;
        const ok = Math.abs(variance) <= pctTol();
        pushCheck({
          kind: "NUC_CONTRACTED_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Contracted PPA + Merchant Mix = 100% (${pb.period})`,
          detail: `Contracted ${contractedPpaMixPct.toFixed(2)}% + Merchant ${merchantSpotMixPct.toFixed(2)}% = ${actualSum.toFixed(2)}% (expected 100.00%).`,
          expectedValue: 100,
          actualValue: actualSum,
          variance,
          unit: "PCT",
          refs: refsOf("CONTRACTED_MIX_PCT", "MERCHANT_MIX_PCT"),
        });
      }

      // Proof 13: Net Debt & Net Leverage
      if (totalDebt !== undefined && unrestrictedCash !== undefined && netDebt !== undefined) {
        const expected = totalDebt - Math.abs(unrestrictedCash);
        const variance = netDebt - expected;
        const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expected)));
        pushCheck({
          kind: "NUC_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Net Debt Tie (${pb.period})`,
          detail: `Total Debt ${formatNucMoney(totalDebt, ccy)} − Cash ${formatNucMoney(Math.abs(unrestrictedCash), ccy)} = ${formatNucMoney(expected, ccy)} vs Reported ${formatNucMoney(netDebt, ccy)}.`,
          expectedValue: expected,
          actualValue: netDebt,
          variance,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      const ndForLev = netDebt ?? (totalDebt !== undefined && unrestrictedCash !== undefined ? totalDebt - Math.abs(unrestrictedCash) : undefined);
      if (netDebtToEbitda !== undefined && ndForLev !== undefined && adjEbitda && adjEbitda > 0) {
        const annEbitda = adjEbitda * pb.ann;
        const expected = ndForLev / annEbitda;
        const variance = netDebtToEbitda - expected;
        const ok = Math.abs(variance) <= ratioTol();
        pushCheck({
          kind: "NUC_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Net Debt / Adj. EBITDA Tie (${pb.period})`,
          detail: `Net Debt ÷ Annualized Adj. EBITDA = ${expected.toFixed(2)}× vs Reported ${netDebtToEbitda.toFixed(2)}×.`,
          expectedValue: expected,
          actualValue: netDebtToEbitda,
          variance,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "TOTAL_DEBT", "CASH", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }

      // Proof 14: Interest Coverage Ratio
      if (interestCoverage !== undefined && adjEbitda !== undefined && interestExpense && Math.abs(interestExpense) > 0) {
        const expected = adjEbitda / Math.abs(interestExpense);
        const variance = interestCoverage - expected;
        const ok = Math.abs(variance) <= ratioTol();
        pushCheck({
          kind: "NUC_INTEREST_COVERAGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Interest Coverage Ratio Tie (${pb.period})`,
          detail: `Adj. EBITDA ÷ Interest Expense = ${expected.toFixed(2)}× vs Reported ${interestCoverage.toFixed(2)}×.`,
          expectedValue: expected,
          actualValue: interestCoverage,
          variance,
          unit: "RATIO",
          refs: refsOf("ADJ_EBITDA", "INT_EXP", "INT_COV"),
        });
      }

      // 5 Subsector-Tiered AMBER Watches
      const effCapFactor = capacityFactorPct ?? expCapFactor;
      if (effCapFactor !== undefined && effCapFactor > 0 && effCapFactor < 88.0) {
        pushCheck({
          kind: "NUC_WATCH_CAPACITY_FACTOR",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Watch: Nuclear Fleet Capacity Factor < 88.0% (${pb.period})`,
          detail: `Capacity factor of ${effCapFactor.toFixed(2)}% falls below institutional baseload threshold (88.0%), signaling unplanned outage or extended refueling duration.`,
          expectedValue: 88.0,
          actualValue: effCapFactor,
          variance: effCapFactor - 88.0,
          unit: "PCT",
          refs: refsOf("CAP_FACTOR_PCT", "NET_GEN_MWH", "INSTALLED_MW"),
        });
      }

      const effNdtCov = ndtCoveragePct ?? expNdtCov;
      if (effNdtCov !== undefined && effNdtCov < 95.0) {
        pushCheck({
          kind: "NUC_WATCH_NDT_COVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Watch: Decommissioning Trust / ARO Coverage < 95.0% (${pb.period})`,
          detail: `Nuclear Decommissioning Trust coverage of ${effNdtCov.toFixed(2)}% falls below 95.0% NRC funding comfort threshold.`,
          expectedValue: 95.0,
          actualValue: effNdtCov,
          variance: effNdtCov - 95.0,
          unit: "PCT",
          refs: refsOf("NDT_FAIR_VALUE", "ARO_LIABILITY", "NDT_COVERAGE_PCT"),
        });
      }

      const ebitdaFloor = sub === "GRID_STORAGE_BESS_OEM" ? 10.0 : 25.0;
      const effEbitdaMgn = adjEbitdaMarginPct ?? (revBasis && revBasis > 0 && adjEbitda !== undefined ? (adjEbitda / revBasis) * 100 : undefined);
      if (effEbitdaMgn !== undefined && effEbitdaMgn < ebitdaFloor) {
        pushCheck({
          kind: "NUC_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Watch: Adj. EBITDA Margin < ${ebitdaFloor.toFixed(1)}% (${pb.period})`,
          detail: `Adj. EBITDA margin of ${effEbitdaMgn.toFixed(2)}% trails the ${ebitdaFloor.toFixed(1)}% ${formatNucSubsectorLabel(sub)} institutional floor.`,
          expectedValue: ebitdaFloor,
          actualValue: effEbitdaMgn,
          variance: effEbitdaMgn - ebitdaFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      const effBtb = bookToBillRatio ?? (newOrders !== undefined && backlogRevBasis && backlogRevBasis > 0 ? newOrders / backlogRevBasis : undefined);
      if (effBtb !== undefined && effBtb < 1.0) {
        pushCheck({
          kind: "NUC_WATCH_BACKLOG_BTB",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Watch: Book-to-Bill Ratio < 1.00× (${pb.period})`,
          detail: `Book-to-Bill of ${effBtb.toFixed(2)}× signals backlog burn exceeding new BESS/power order intake.`,
          expectedValue: 1.0,
          actualValue: effBtb,
          variance: effBtb - 1.0,
          unit: "RATIO",
          refs: refsOf("BOOK_TO_BILL", "NEW_ORDERS", "END_BACKLOG"),
        });
      }

      const effLev = netDebtToEbitda ?? (ndForLev !== undefined && adjEbitda && adjEbitda > 0 ? ndForLev / (adjEbitda * pb.ann) : undefined);
      if (effLev !== undefined && effLev > 3.5) {
        pushCheck({
          kind: "NUC_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Watch: Net Debt / Adj. EBITDA > 3.50× (${pb.period})`,
          detail: `Net leverage of ${effLev.toFixed(2)}× exceeds the 3.50× investment-grade nuclear/power threshold.`,
          expectedValue: 3.5,
          actualValue: effLev,
          variance: effLev - 3.5,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      schedule.push({
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: sub,
        moneyScale: tbl.moneyScale,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        nuclearGenRev,
        uraniumFuelRev,
        bessStorageRev,
        otherPowerRev,
        totalRevenue,
        coreNuclearPowerMixPct,
        installedCapacityMw,
        capacityFactorPct: effCapFactor,
        netGenerationMwh,
        realizedPowerPricePerMwh,
        ptcZecCredits,
        uraniumVolumeLbs,
        realizedUraniumPricePerLb,
        swuVolume,
        realizedSwuPrice,
        swuEnrichmentRev,
        bessDeployedGwh,
        bessPricePerKwh,
        begBacklog,
        newOrders,
        endBacklog,
        bookToBillRatio: effBtb,
        fuelCostPerMwh,
        omCostPerMwh,
        totalGenCostPerMwh,
        directGenCost,
        costOfPowerFuel,
        grossProfit,
        grossMarginPct,
        operatingIncome,
        depreciationAmort,
        ebitdaAdj,
        adjEbitda,
        adjEbitdaMarginPct: effEbitdaMgn,
        maintRefuelCapex,
        growthBessCapex,
        totalCapex,
        capexIntensityPct,
        operatingCashFlow,
        freeCashFlow,
        fcfConversionPct,
        ndtFairValue,
        aroLiability,
        ndtCoveragePct: effNdtCov,
        netUnderfundedAro,
        contractedPpaMixPct,
        merchantSpotMixPct,
        interestExpense,
        interestCoverage,
        totalDebt,
        unrestrictedCash,
        netDebt,
        netDebtToEbitda: effLev,
      });
    }

    // Proof 5: Series-grouped Consecutive Period Ending Backlog -> Next Period Beginning Backlog
    for (const sk of ["FY", "Q", "H"] as const) {
      const grp = carryList.filter((x) => x.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < grp.length; i++) {
        const prev = grp[i - 1]!;
        const curr = grp[i]!;
        if (curr.seqStep - prev.seqStep !== 1) continue;
        if (prev.endBacklog !== undefined && curr.begBacklog !== undefined) {
          const variance = curr.begBacklog - prev.endBacklog;
          const ok = Math.abs(variance) <= moneyTol(tbl.moneyScale, Math.max(Math.abs(curr.begBacklog), Math.abs(prev.endBacklog)));
          checks.push({
            id: `NUC-${checkSeq++}`,
            kind: "NUC_BACKLOG_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: `${prev.period} → ${curr.period}`,
            currency: ccy,
            title: `Backlog Carryforward (${prev.period} → ${curr.period})`,
            detail: `${prev.period} Ending Backlog ${formatNucMoney(prev.endBacklog, ccy)} → ${curr.period} Beginning Backlog ${formatNucMoney(curr.begBacklog, ccy)}.`,
            expectedValue: prev.endBacklog,
            actualValue: curr.begBacklog,
            variance,
            unit: "MONEY",
            refs: [prev.endRef, curr.begRef].filter((x): x is NucAuditRef => Boolean(x)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: NucAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const primaryTbl = tables[0]!;
  const primarySched = schedule.filter((s) => s.sheetName === primaryTbl.sheetName).sort((a, b) => a.seq - b.seq);
  const latest = primarySched[primarySched.length - 1] ?? schedule[schedule.length - 1];

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: primaryTbl.currency,
      subsector: primaryTbl.subsector,
      subsectorLabel: formatNucSubsectorLabel(primaryTbl.subsector),
      primaryLatestPeriod: latest?.period,
      latestTotalRevenue: latest?.totalRevenue ?? latest?.nuclearGenRev ?? latest?.uraniumFuelRev ?? latest?.swuEnrichmentRev ?? latest?.bessStorageRev,
      latestCapacityFactorPct: latest?.capacityFactorPct,
      latestNetGenerationMwh: latest?.netGenerationMwh,
      latestRealizedPowerPrice: latest?.realizedPowerPricePerMwh,
      latestEndBacklog: latest?.endBacklog,
      latestBookToBill: latest?.bookToBillRatio,
      latestGrossMarginPct: latest?.grossMarginPct,
      latestAdjEbitdaMarginPct: latest?.adjEbitdaMarginPct,
      latestNdtCoveragePct: latest?.ndtCoveragePct,
      latestFcfConversionPct: latest?.fcfConversionPct,
      latestInterestCoverage: latest?.interestCoverage,
      latestNetDebtToEbitda: latest?.netDebtToEbitda,
    },
    schedule,
    checks,
    warnings,
  };
}

export function renderNuclearPowerStorageAuditMarkdown(
  report: NucAuditReport,
  engagement?: EngagementMetadata,
): string {
  // RT112-17: Escape pipe delimiters & strip newlines so untrusted clientName/period/title cannot inject forged Markdown table rows!
  const escMd = (v: unknown): string =>
    String(v ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\|/g, "\\|")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .trim();
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    "# Crossfoot Institutional Nuclear, Uranium & Grid BESS Infrastructure Audit Memo",
    "",
    `- **Client / Target:** ${escMd(engagement?.clientName || report.sourceName)}`,
    `- **Subsector:** ${escMd(m.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
    `- **Latest Period (${escMd(m.primaryLatestPeriod ?? "—")}):** Revenue ${m.latestTotalRevenue !== undefined ? formatNucMoney(m.latestTotalRevenue, ccy) : "—"} · Capacity Factor ${m.latestCapacityFactorPct !== undefined ? `${m.latestCapacityFactorPct.toFixed(2)}%` : "—"} · NDT/ARO Coverage ${m.latestNdtCoveragePct !== undefined ? `${m.latestNdtCoveragePct.toFixed(2)}%` : "—"} · Adj. EBITDA Margin ${m.latestAdjEbitdaMarginPct !== undefined ? `${m.latestAdjEbitdaMarginPct.toFixed(2)}%` : "—"} · Net Leverage ${m.latestNetDebtToEbitda !== undefined ? `${m.latestNetDebtToEbitda.toFixed(2)}×` : "—"}`,
    "",
    "## Reconciliation Findings",
    "| ID | Period | Check | Expected | Actual | Variance | Status |",
    "| --- | --- | --- | ---: | ---: | ---: | --- |",
  ];
  const fmtVal = (v: number | undefined, u: NucAuditCheck["unit"], c: string) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return `${v.toFixed(2)}%`;
    if (u === "RATIO") return `${v.toFixed(2)}×`;
    if (u === "RATE") return `${formatNucCurrencySymbol(c)}${v.toFixed(2)}`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatNucMoney(v, c);
  };
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.period)} | ${escMd(c.title)} | ${escMd(fmtVal(c.expectedValue, c.unit, c.currency))} | ${escMd(fmtVal(c.actualValue, c.unit, c.currency))} | ${escMd(fmtVal(c.variance, c.unit, c.currency))} | **${c.status}** |`,
    );
  }
  return lines.join("\n");
}
