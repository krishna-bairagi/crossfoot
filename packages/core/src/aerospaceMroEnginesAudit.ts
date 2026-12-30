/**
 * Crossfoot v11.2.0 (HISTORIC 90-PILLAR IC DEAL-ROOM & 1,250 CANONICAL FUNCTIONS MILESTONE!) — Commercial Engine #90:
 * Institutional Aerospace & Defense Tier-1 Aftermarket, Jet Engines, Avionics & MRO Economics Audit Engine
 *
 * Covers global Jet Engine OEMs, Proprietary Aerospace Aftermarket Compounders & Commercial MRO Leaders:
 *   GE Aerospace (GE), Safran (SAF), Rolls-Royce (RR.), MTU Aero Engines (MTX), TransDigm Group (TDG),
 *   HEICO (HEI), Howmet Aerospace (HWM), Curtiss-Wright (CW), Woodward (WWD), StandardAero (SARO),
 *   AAR Corp (AIR), FTAI Aviation (FTAI), Melrose Industries / GKN Aerospace (MRO.L), Loar Holdings (LOAR),
 *   Senior plc (SNR), Moog (MOG.A), Astronics (ATRO).
 *
 * Deterministic Institutional Proofs (16 Core Proofs + 2 Consecutive Multi-Period Carryforwards + 5 Peer-Tiered AMBER Watches):
 *   1. AERO_REV_MIX_PROOF: Commercial Aftermarket + Commercial OE (+ Defense Propulsion / Other) = Total Revenue & Aftermarket Mix %
 *   2. AERO_EFH_SHOP_PROOF: Engine Flying Hours (EFH) × Rev/EFH = PBH/LTSA Services Revenue; AND Shop Visits × Rev/Shop Visit = MRO Revenue
 *   3. AERO_ORDERS_BTB_PROOF: Orders ÷ Total Revenue = Book-to-Bill (×); AND Beginning Backlog + Orders − Revenue (+ FX/Adj) = Ending Backlog
 *   4. AERO_BACKLOG_CARRYFORWARD_PROOF: Current Beginning Backlog = Consecutive Prior Period Ending Backlog (strict FY/Q/H seriesKey)
 *   5. AERO_INSTALLED_BASE_ROLLFORWARD_PROOF: Beginning Installed Fleet + Engine Deliveries − Engine Retirements = Ending Installed Fleet
 *   6. AERO_INSTALLED_BASE_CARRYFORWARD_PROOF: Current Beginning Installed Fleet = Consecutive Prior Period Ending Fleet (strict FY/Q/H)
 *   7. AERO_LTSA_CONTRACT_PROOF: Beginning Net LTSA Contract Asset + LTSA Revenue/Billings − LTSA Cash/Costs = Ending Net LTSA Asset & LTSA % of Rev
 *   8. AERO_GROSS_MARGIN_PROOF: Total Revenue − Cost of Sales = Gross Profit & Gross Margin %
 *   9. AERO_RD_INTENSITY_PROOF: Company-Funded R&D + Customer-Funded R&D = Total R&D; AND Company-Funded R&D ÷ Total Revenue = R&D Intensity %
 *  10. AERO_OP_PROFIT_PROOF: Gross Profit − R&D − SG&A = Operating Income (EBIT) & Operating Margin %
 *  11. AERO_EBITDA_BRIDGE_PROOF: Operating Income + D&A (+ Non-GAAP / SBC Adjustments) = Adjusted EBITDA & Adj. EBITDA Margin %
 *  12. AERO_AFTERMARKET_MARGIN_PROOF: Commercial Aftermarket Operating Profit ÷ Commercial Aftermarket Revenue × 100 = Aftermarket Margin %
 *  13. AERO_FCF_CONV_PROOF: CFO − CapEx = Free Cash Flow & FCF Conversion % (FCF ÷ Adj. Net Income or FCF ÷ Adj. EBITDA)
 *  14. AERO_ROIC_PROOF: Annualized NOPAT ÷ Avg/Ending Invested Capital = ROIC %
 *  15. AERO_NET_DEBT_PROOF: Total Debt − Cash & Equivalents = Net Debt
 *  16. AERO_LEVERAGE_PROOF: Net Debt ÷ Annualized Adj. EBITDA = Net Debt / Adj. EBITDA (×)
 *
 * 5 Peer-Tiered AMBER Watches:
 *   - AERO_WATCH_BOOK_TO_BILL: Book-to-Bill < 1.00× (backlog contraction)
 *   - AERO_WATCH_AFTERMARKET_MIX: Aftermarket Mix < 40% (Engines/Proprietary) or < 30% (Avionics/MRO)
 *   - AERO_WATCH_EBITDA_MARGIN: Adj. EBITDA Margin < 20% (Engines) / < 35% (Proprietary Aftermarket) / < 15% (Avionics/MRO)
 *   - AERO_WATCH_FCF_CONV: FCF Conversion < 70% (LTSA / shop-visit working capital drag)
 *   - AERO_WATCH_LEVERAGE: Net Debt / Adj. EBITDA > 3.5× (Engines/Avionics) or > 6.0× (Proprietary Aftermarket) OR Adj. EBITDA <= 0 with Net Debt > 0
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type AeroMroSubsector =
  | "COMMERCIAL_JET_ENGINES"
  | "HIGH_MARGIN_PROPRIETARY_AFTERMARKET"
  | "AVIONICS_MRO_SERVICES"
  | "GENERAL_AEROSPACE_MRO";

export type AeroMroAuditCheckKind =
  | "AERO_REV_MIX_PROOF"
  | "AERO_EFH_SHOP_PROOF"
  | "AERO_ORDERS_BTB_PROOF"
  | "AERO_BACKLOG_CARRYFORWARD_PROOF"
  | "AERO_INSTALLED_BASE_ROLLFORWARD_PROOF"
  | "AERO_INSTALLED_BASE_CARRYFORWARD_PROOF"
  | "AERO_LTSA_CONTRACT_PROOF"
  | "AERO_GROSS_MARGIN_PROOF"
  | "AERO_RD_INTENSITY_PROOF"
  | "AERO_OP_PROFIT_PROOF"
  | "AERO_EBITDA_BRIDGE_PROOF"
  | "AERO_AFTERMARKET_MARGIN_PROOF"
  | "AERO_FCF_CONV_PROOF"
  | "AERO_ROIC_PROOF"
  | "AERO_NET_DEBT_PROOF"
  | "AERO_LEVERAGE_PROOF"
  | "AERO_WATCH_BOOK_TO_BILL"
  | "AERO_WATCH_AFTERMARKET_MIX"
  | "AERO_WATCH_EBITDA_MARGIN"
  | "AERO_WATCH_FCF_CONV"
  | "AERO_WATCH_LEVERAGE"
  | "AERO_DOMAIN_PROOF"
  | "AERO_EVAL_ERROR";

export interface AeroMroAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface AeroMroAuditCheck {
  id: string;
  kind: AeroMroAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency?: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "COUNT" | "PER_UNIT" | "HOURS";
  refs: AeroMroAuditRef[];
}

export interface AeroMroPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: AeroMroSubsector;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  // Revenue Mix
  aftermarketRevenue?: number;
  oeRevenue?: number;
  defensePropulsionRevenue?: number;
  totalRevenue?: number;
  aftermarketMixPct?: number;
  // Engine Flying Hours & Shop Visits
  engineFlyingHours?: number;
  revPerEfh?: number;
  pbhLtsaRevenue?: number;
  shopVisits?: number;
  revPerShopVisit?: number;
  mroOverhaulRevenue?: number;
  // Orders & Backlog Rollforward
  orders?: number;
  bookToBill?: number;
  begBacklog?: number;
  backlogFxAdj?: number;
  endBacklog?: number;
  // Installed Engine Fleet Rollforward
  begInstalledFleet?: number;
  engineDeliveries?: number;
  engineRetirements?: number;
  endInstalledFleet?: number;
  // LTSA Contract Asset Rollforward
  begLtsaAsset?: number;
  ltsaAdditions?: number;
  ltsaCollections?: number;
  endLtsaAsset?: number;
  ltsaPctOfRev?: number;
  // Margins, R&D & Aftermarket Profitability
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  companyRd?: number;
  customerRd?: number;
  totalRd?: number;
  rdIntensityPct?: number;
  sgaExpense?: number;
  operatingIncome?: number;
  operatingMarginPct?: number;
  depreciationAmort?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  aftermarketOpProfit?: number;
  aftermarketMarginPct?: number;
  // FCF, ROIC & Net Leverage
  operatingCashFlow?: number;
  capex?: number;
  freeCashFlow?: number;
  adjNetIncome?: number;
  fcfConversionPct?: number;
  nopat?: number;
  investedCapital?: number;
  roicPct?: number;
  totalDebt?: number;
  cashAndEquivalents?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface AeroMroAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: AeroMroSubsector;
  subsectorLabel: string;
  latestTotalRevenue?: number;
  latestAftermarketMixPct?: number;
  latestBookToBill?: number;
  latestEndBacklog?: number;
  latestEndInstalledFleet?: number;
  latestShopVisits?: number;
  latestEngineFlyingHours?: number;
  latestGrossMarginPct?: number;
  latestRdIntensityPct?: number;
  latestOperatingMarginPct?: number;
  latestAdjEbitdaMarginPct?: number;
  latestAftermarketMarginPct?: number;
  latestFcfConversionPct?: number;
  latestFreeCashFlow?: number;
  latestRoicPct?: number;
  latestNetDebtToEbitda?: number;
}

export interface AeroMroAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AeroMroAuditMetrics;
  schedule: AeroMroPeriodSchedule[];
  checks: AeroMroAuditCheck[];
  warnings: string[];
}

export interface AeroMroAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface AeroMroAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatAeroMroSubsectorLabel(sub: AeroMroSubsector): string {
  switch (sub) {
    case "COMMERCIAL_JET_ENGINES":
      return "Commercial Jet Engines & Propulsion OEM";
    case "HIGH_MARGIN_PROPRIETARY_AFTERMARKET":
      return "Proprietary Aerospace Aftermarket Compounder";
    case "AVIONICS_MRO_SERVICES":
      return "Avionics, Actuation & Independent MRO";
    default:
      return "Aerospace Aftermarket & MRO";
  }
}

export function formatAeroMroCurrencySymbol(ccy: string): string {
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

export function formatAeroMroMoney(val: number, ccy = "USD"): string {
  const sym = formatAeroMroCurrencySymbol(ccy);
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

function detectVolumeScaleFromText(text: string): number | undefined {
  const s = text.replace(/\u00A0/g, " ").toLowerCase();
  if (/\b(?:billions?|bn)\b/i.test(s)) return 1e9;
  if (/\b(?:millions?|mm)\b|\(\s*(?:m|mm)\s*(?:hours?|hrs?|efh|visits?|engines?|units?)?\s*\)/i.test(s)) {
    return 1e6;
  }
  if (/\b(?:thousands?|000s)\b|'000s?\b|\(\s*k\s*(?:hours?|hrs?|efh|visits?|engines?|units?)?\s*\)/i.test(s)) {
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
  s = s
    .replace(/\s*(?:x|×|engines?|visits?|hours?|hrs?|efh|\/(?:efh|hr|hour|visit|shop\s*visit|engine))$/i, "")
    .trim();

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
  | "AFTERMARKET_REV"
  | "OE_REV"
  | "DEFENSE_PROP_REV"
  | "TOTAL_REV"
  | "AFTERMARKET_MIX_PCT"
  | "EFH"
  | "REV_PER_EFH"
  | "PBH_LTSA_REV"
  | "SHOP_VISITS"
  | "REV_PER_SHOP_VISIT"
  | "MRO_OVERHAUL_REV"
  | "ORDERS"
  | "BOOK_TO_BILL"
  | "BEG_BACKLOG"
  | "BACKLOG_FX_ADJ"
  | "END_BACKLOG"
  | "BEG_FLEET"
  | "ENGINE_DELIVERIES"
  | "ENGINE_RETIREMENTS"
  | "END_FLEET"
  | "BEG_LTSA_ASSET"
  | "LTSA_ADDITIONS"
  | "LTSA_COLLECTIONS"
  | "END_LTSA_ASSET"
  | "LTSA_PCT_REV"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "COMPANY_RD"
  | "CUSTOMER_RD"
  | "TOTAL_RD"
  | "RD_INTENSITY_PCT"
  | "SGA_EXPENSE"
  | "OP_INCOME"
  | "OP_MARGIN_PCT"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "AFTERMARKET_OP_PROFIT"
  | "AFTERMARKET_MARGIN_PCT"
  | "CFO"
  | "CAPEX"
  | "FCF"
  | "ADJ_NET_INCOME"
  | "FCF_CONV_PCT"
  | "NOPAT"
  | "INVESTED_CAPITAL"
  | "ROIC_PCT"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

const VOLUME_OR_UNIT_KEYS = new Set<FieldKey>([
  "AFTERMARKET_MIX_PCT",
  "EFH",
  "REV_PER_EFH",
  "SHOP_VISITS",
  "REV_PER_SHOP_VISIT",
  "BOOK_TO_BILL",
  "BEG_FLEET",
  "ENGINE_DELIVERIES",
  "ENGINE_RETIREMENTS",
  "END_FLEET",
  "LTSA_PCT_REV",
  "GROSS_MARGIN_PCT",
  "RD_INTENSITY_PCT",
  "OP_MARGIN_PCT",
  "ADJ_EBITDA_MARGIN_PCT",
  "AFTERMARKET_MARGIN_PCT",
  "FCF_CONV_PCT",
  "ROIC_PCT",
  "NET_DEBT_EBITDA",
]);

const VOL_SCALE_KEYS = new Set<FieldKey>([
  "EFH",
  "SHOP_VISITS",
  "BEG_FLEET",
  "ENGINE_DELIVERIES",
  "ENGINE_RETIREMENTS",
  "END_FLEET",
]);

const PER_UNIT_MONEY_KEYS = new Set<FieldKey>(["REV_PER_EFH", "REV_PER_SHOP_VISIT"]);

function detectRowScaleOverride(label: string, key: FieldKey, sheetMoneyScale: number): number | undefined {
  if (VOL_SCALE_KEYS.has(key)) return detectVolumeScaleFromText(label);
  if (PER_UNIT_MONEY_KEYS.has(key)) return detectMoneyScaleFromText(label);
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
    return {
      label: s,
      ann: isSix ? 2 : 12 / 9,
      seq: yr * 100 + (isSix ? 6 : 9),
      seriesKey: isSix ? "H" : "YTD",
      seqStep: isSix ? yr * 2 : yr * 12 + 9,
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
  ref: AeroMroAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: AeroMroAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: AeroMroSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: AeroMroAuditRef }>;
  }>;
}

function classifyAeroMroRow(label: string): { key: FieldKey; priority: number; additive?: boolean; isStrongSignal?: boolean } | null {
  const low = label.replace(/\u00A0/g, " ").trim().toLowerCase();
  if (!low) return null;

  // 1. Aftermarket Operating Profit & Margin (match BEFORE Aftermarket Revenue & Operating Income!)
  if (/\b(?:commercial\s+)?aftermarket\s+(?:operating\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "AFTERMARKET_MARGIN_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:commercial\s+)?aftermarket\s+(?:operating\s+(?:profit|income)|ebit|segment\s+profit)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "AFTERMARKET_OP_PROFIT", priority: 4, isStrongSignal: true };
  }

  // 2. Engine Flying Hours (EFH), Rev/EFH, PBH/LTSA Revenue, Shop Visits & Rev/Shop Visit
  if (/\b(?:revenue|rate|price)\s+per\s+(?:engine\s+flying\s+hour|efh|flying\s+hour)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_EFH", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:engine\s+flying\s+hours?|large\s+engine\s+flying\s+hours?|\befh\b)\b/i.test(low) && !/%|\b(?:per|revenue|rate|change|growth|yoy|of\s+2019)\b/i.test(low)) {
    return { key: "EFH", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:pbh|power-?by-?the-?hour|ltsa|flight\s+hour\s+agreement)\s+(?:services?\s+)?(?:revenues?|sales)\b/i.test(low) && !/%|\b(?:mix|share|margin|change|growth|yoy|asset|liability|backlog)\b/i.test(low)) {
    return { key: "PBH_LTSA_REV", priority: /\b(?:pbh|power-?by-?the-?hour|services?)\b/i.test(low) ? 5 : 4, isStrongSignal: true };
  }
  if (/\b(?:revenue|average\s+revenue|price)\s+per\s+(?:engine\s+)?shop\s+visit\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "REV_PER_SHOP_VISIT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:engine\s+|commercial\s+)?shop\s+visits?\b/i.test(low) && !/%|\b(?:per|revenue|cost|margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "SHOP_VISITS", priority: 4, isStrongSignal: true };
  }
  if (
    (/\b(?:mro|overhaul|maintenance,?\s+repair\s+(?:&|and)\s+overhaul)\s+(?:services?\s+)?(?:revenues?|sales)\b/i.test(low) ||
      /\bcommercial\s+maintenance\s*\(?mro\)?(?:\s+(?:revenues?|sales))?\b/i.test(low)) &&
    !/%|\b(?:mix|share|margin|change|growth|yoy|backlog)\b/i.test(low)
  ) {
    return { key: "MRO_OVERHAUL_REV", priority: 4, isStrongSignal: true };
  }

  // 3. LTSA Contract Asset Rollforward (match BEFORE generic Revenue/Cash/Assets!)
  if (/\bltsa\b.*(?:%|\bof\s+(?:total\s+)?(?:revenue|sales)\b)/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "LTSA_PCT_REV", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:ltsa|long-?term\s+service\s+agreement)\s+(?:net\s+)?(?:contract\s+)?(?:asset|balance)\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_LTSA_ASSET", priority: 4, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_LTSA_ASSET", priority: 4, isStrongSignal: true };
    return { key: "END_LTSA_ASSET", priority: 3, isStrongSignal: true };
  }
  if (/\b(?:net\s+)?contract\s+assets?\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_LTSA_ASSET", priority: 2, isStrongSignal: false };
    return { key: "END_LTSA_ASSET", priority: 2, isStrongSignal: false };
  }
  if (/\bltsa\s+(?:additions?|revenue\s+recognized|unbilled\s+additions?|billings?\s+added)\b/i.test(low) && !/%/.test(low)) {
    return { key: "LTSA_ADDITIONS", priority: 4, isStrongSignal: true };
  }
  if (/\bltsa\s+(?:cash\s+collected|collections?|billings?\s+collected|amortization|utilization|settlements?)\b/i.test(low) && !/%/.test(low)) {
    return { key: "LTSA_COLLECTIONS", priority: 4, isStrongSignal: true };
  }

  // 4. Installed Engine Fleet Rollforward
  if (/\b(?:installed\s+(?:engine\s+)?(?:fleet|base)|active\s+engine\s+fleet|commercial\s+engine\s+fleet)\b/i.test(low) && !/%|\b(?:revenue|sales|margin|change|growth|yoy)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_FLEET", priority: 4, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) return { key: "END_FLEET", priority: /\b(?:ending|closing)\b/i.test(low) ? 4 : 3, isStrongSignal: true };
    return { key: "END_FLEET", priority: 3, isStrongSignal: true };
  }
  if (/\b(?:engine\s+deliveries|new\s+engines?\s+delivered|commercial\s+engine\s+deliveries)\b/i.test(low) && !/%|\b(?:revenue|sales|value|change|growth|yoy)\b/i.test(low)) {
    return { key: "ENGINE_DELIVERIES", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:engine\s+retirements?|retired\s+engines?|fleet\s+retirements?)\b/i.test(low) && !/%|\b(?:rate|change|growth|yoy)\b/i.test(low)) {
    return { key: "ENGINE_RETIREMENTS", priority: 4, isStrongSignal: true };
  }

  // 5. Orders, Book-to-Bill & Backlog Rollforward (match Backlog Additions/Orders into ORDERS BEFORE END_BACKLOG!)
  if (/\bbook[- ]to[- ]bill\b/i.test(low) && !/%|\b(?:change|yoy)\b/i.test(low)) {
    return { key: "BOOK_TO_BILL", priority: 4, isStrongSignal: false };
  }
  if (/\bbacklog\s+(?:additions?|intake|orders?|bookings?)\b/i.test(low) && !/%|\b(?:change|growth|yoy|cancellation)\b/i.test(low)) {
    return { key: "ORDERS", priority: 3, isStrongSignal: false };
  }
  if (/\b(?:total\s+|aerospace\s+|commercial\s+|firm\s+|new\s+)?orders(?:\s+booked|\s+intake)?\b/i.test(low) && !/%|\b(?:backlog|book[- ]to[- ]bill|change|growth|yoy|cancellation)\b/i.test(low)) {
    return { key: "ORDERS", priority: /\b(?:total|firm)\b/i.test(low) ? 4 : 3, isStrongSignal: false };
  }
  if (/\bbacklog\b/i.test(low) && !/%|\b(?:additions?|intake|orders?|bookings?|months?|years?|coverage|change|growth|yoy)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_BACKLOG", priority: 4, isStrongSignal: false };
    if (/\b(?:fx|foreign\s+exchange|adjustments?|revaluations?|cancellations?|acquisitions?)\b/i.test(low)) {
      return { key: "BACKLOG_FX_ADJ", priority: 4, isStrongSignal: false };
    }
    if (/\b(?:ending|closing|end\.?|total)\b/i.test(low)) {
      return { key: "END_BACKLOG", priority: /\b(?:ending|closing)\b/i.test(low) ? 4 : 3, isStrongSignal: false };
    }
    return { key: "END_BACKLOG", priority: 3, isStrongSignal: false };
  }

  // 6. Aftermarket Mix %
  if (
    /\b(?:commercial\s+)?aftermarket(?:\s+(?:revenue|sales))?\s+(?:(?:as\s+(?:a\s+)?)?%|mix|share|penetration)\b/i.test(low) ||
    (/\baftermarket\s+(?:revenues?|sales)\b/i.test(low) && /%/.test(low))
  ) {
    if (!/\b(?:change|growth|yoy|bps|variance|margin)\b/i.test(low)) {
      return { key: "AFTERMARKET_MIX_PCT", priority: 4, isStrongSignal: true };
    }
    return null;
  }

  // 7. Cost of Sales (match BEFORE Total Revenue!)
  if (/\b(?:cost\s+of\s+(?:sales|goods\s+sold|revenues?|products?\s+and\s+services?)|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "COGS", priority: 4 };
  }

  // 8. Revenue Mix (Commercial Aftermarket + Commercial OE + Defense Propulsion / Other = Total Revenue)
  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|backlog|orders|per\s+(?:efh|hour|visit)|pbh|ltsa|mro|overhaul)\b/i;
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  if (/\b(?:commercial\s+aftermarket|aftermarket\s+(?:&|and)\s+services?|commercial\s+services?|spare\s+parts\s+(?:&|and)\s+services?|flight\s+support\s+group)\s*(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const strongAm = /\b(?:aftermarket|spare\s+parts|flight\s+support\s+group)\b/i.test(low);
    return { key: "AFTERMARKET_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: strongAm };
  }
  if (/\b(?:commercial\s+oe(?:m)?|original\s+equipment|commercial\s+equipment|new\s+engine\s+oe|electronic\s+technologies\s+group)\s*(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const strongOe = /\b(?:commercial\s+oe|new\s+engine\s+oe|electronic\s+technologies\s+group)\b/i.test(low);
    return { key: "OE_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: strongOe };
  }
  if (/\b(?:defense\s+(?:&|and)\s+propulsion(?:\s+technologies)?|\bdpt\b|defense\s+propulsion|military\s+(?:engines?|propulsion)|defense\s*(?:&|and)\s*other|other\s+aerospace)\s*(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    return { key: "DEFENSE_PROP_REV", priority: isTotalSub ? 4 : 3, additive: !isTotalSub };
  }
  if (
    /\b(?:total\s+(?:aerospace\s+)?(?:net\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+sales|total\s+revenues?)\b/i.test(low) &&
    !/%|\b(?:aftermarket|oe|oem|defense|pbh|ltsa|mro|overhaul|per|margin|growth|change|yoy|bps|cost\s+of|cogs)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: 4 };
  }

  // 9. Gross Profit, R&D Intensity, SG&A, NOPAT, EBIT & Adj. EBITDA (handle "Gross Margin ($M)" / "(€m)" / "($ in millions)" as GROSS_PROFIT!)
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
  if (/\b(?:company[- ]funded|self[- ]funded|internal)\s+(?:r\s*&\s*d|research\s+(?:&|and)\s+development|engineering)\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "COMPANY_RD", priority: 5, isStrongSignal: false };
  }
  if (/\b(?:customer[- ]funded|government[- ]funded|partner[- ]funded)\s+(?:r\s*&\s*d|research\s+(?:&|and)\s+development|engineering)\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "CUSTOMER_RD", priority: 4, isStrongSignal: false };
  }
  if (/\b(?:total\s+(?:r\s*&\s*d|research\s+(?:&|and)\s+development)|(?:r\s*&\s*d|research\s+(?:&|and)\s+development)(?:\s+expenses?)?)\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: /\btotal\b/i.test(low) ? "TOTAL_RD" : "COMPANY_RD", priority: 4 };
  }

  if (/\b(?:sg&a|selling,?\s+general\s+(?:and|&)\s+administrative)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:ratio|margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "SGA_EXPENSE", priority: 4 };
  }
  if (/\b(?:operating\s+(?:income\s+)?margin|ebit\s+margin)\b/i.test(low) && !/\b(?:aftermarket|change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "OP_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps|variance)\b/i.test(low)) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 4 };
  }
  if (/\b(?:ebitda\s+adj(?:ustments?)?|non-?gaap\s+adj(?:ustments?)?|sbc\s+(?:&|and)\s+adj(?:ustments?)?)\b/i.test(low) && !/%/.test(low)) {
    return { key: "EBITDA_ADJ", priority: 3 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\b(?:margin|ratio|debt|leverage|adjustments?|conversion|ebitdar|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  // NOPAT BEFORE Operating Income
  if (/\b(?:nopat|net\s+operating\s+profit\s+after\s+tax|after-?tax\s+operating\s+income)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "NOPAT", priority: 4 };
  }
  if (/\b(?:operating\s+(?:income|earnings?|profit)|\bebit\b)\b/i.test(low) && !/%|\b(?:aftermarket|margin|cash\s+flow|cfo|after-?tax|nopat|before\s+d\s*&\s*a|change|growth|yoy)\b/i.test(low)) {
    return { key: "OP_INCOME", priority: 4 };
  }
  if (/\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|d\s*&\s*a)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "DA", priority: 3 };
  }

  // 10. Cash Flow, FCF Conversion, ROIC & Net Leverage
  if (/\b(?:fcf|free\s+cash\s+flow)\s+conversion\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "FCF_CONV_PCT", priority: 4 };
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|conversion|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low) && !/%|\b(?:intensity|ratio|margin|change|growth|yoy)\b/i.test(low)) return { key: "CAPEX", priority: 4 };
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:conversion|ratio|margin|yield|change|growth|yoy)\b/i.test(low)) return { key: "FCF", priority: 4 };
  if (/\b(?:adj(?:usted)?\.?\s+)?net\s+income\b/i.test(low) && !/%|\b(?:margin|per\s+share|eps|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_NET_INCOME", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:roic|return\s+on\s+invested\s+capital)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) return { key: "ROIC_PCT", priority: 4 };
  if (/\b(?:invested\s+capital|average\s+invested\s+capital)\b/i.test(low) && !/%|\b(?:return|roic|change|growth|yoy)\b/i.test(low)) {
    return { key: "INVESTED_CAPITAL", priority: 4 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:cash\s+(?:and|&)\s+cash\s+equivalents?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|ltsa)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

const EXPLICIT_AERO_MRO_ISSUER_OR_TERM_RE =
  /\b(?:ge\s+aerospace|safran|rolls-?royce|mtu\s+aero|transdigm|heico|howmet\s+aerospace|curtiss-?wright|woodward|standardaero|aar\s+corp|ftai\s+aviation|melrose\s+industries|gkn\s+aerospace|loar\s+holdings|engine\s+flying\s+hours?|shop\s+visits?|ltsa\s+(?:net\s+)?contract|power-?by-?the-?hour|commercial\s+aftermarket|pma\s+parts)\b/i;

function detectAeroMroSubsector(bannerText: string, corpus: string): AeroMroSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[AeroMroSubsector, number]> = [
    ["COMMERCIAL_JET_ENGINES", scoreFor(/\b(?:ge\s+aerospace|safran|rolls-?royce|mtu\s+aero|standardaero|ftai\s+aviation|engine\s+flying\s+hours?|leap|trent|shop\s+visits?|ltsa)\b/i)],
    ["HIGH_MARGIN_PROPRIETARY_AFTERMARKET", scoreFor(/\b(?:transdigm|heico|howmet|melrose|loar\s+holdings|proprietary\s+aftermarket|pma\s+parts|sole-?source)\b/i)],
    ["AVIONICS_MRO_SERVICES", scoreFor(/\b(?:curtiss-?wright|woodward|aar\s+corp|moog|senior\s+plc|astronics|avionics|actuation|independent\s+mro)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_AEROSPACE_MRO";
}

function isNonAeroMroSheet(bannerText: string, corpus: string): boolean {
  // RT102-01 & RT102-02: Explicit Aerospace MRO / Engine issuer in the sheet banner/title overrides incidental peer/customer/ARR mentions in body rows,
  // while non-aero verticals (Defense Primes, RTX/Boeing Defense, Airlines, EPC, MedTech, Lessors, Semis, Auto OEMs) are strictly excluded!
  const bannerLow = bannerText.toLowerCase();
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  const NON_AERO_PATTERNS = [
    // Defense Primes / GovCon (Pillar 40)
    /\b(?:lockheed\s+martin|northrop\s+grumman|general\s+dynamics|l3harris|huntington\s+ingalls|bae\s+systems|raytheon|\brtx\b|boeing\s+defense|funded\s+backlog|unfunded\s+backlog|cost-?plus|fixed-?price\s+incentive|dfars|eac\s+adjustments?)\b/i,
    // Commercial Airlines (Pillar 36)
    /\b(?:available\s+seat\s+miles|\basm\b|\brasm\b|\bcasm\b|passenger\s+load\s+factor|revenue\s+passenger\s+miles|\brpm\b|delta\s+air|united\s+airlines|american\s+airlines|southwest\s+airlines|ryanair|lufthansa)\b/i,
    // EPC / Construction, MedTech, Aircraft/Equipment Lessors, Semis, Auto OEMs
    /\b(?:fluor\b|jacobs\s+solutions|aecom|quanta\s+services|bechtel|engineering\s*(?:&|and)\s*construction|aggregates\s+tons)\b/i,
    /\b(?:medtronic|stryker|boston\s+scientific|intuitive\s+surgical|surgical\s+procedures?|procedures?\s+per\s+system)\b/i,
    /\b(?:aercap|air\s+lease\s+corp|aircraft\s+leasing|fleet\s+oec|dollar\s+utilization|united\s+rentals)\b/i,
    /\b(?:wafer\s+starts|foundry|tsmc|asml|applied\s+materials|lam\s+research|\bkla\b|nvidia|\bamd\b)\b/i,
    /\b(?:vehicle\s+deliveries|ford\s+motor|general\s+motors|stellantis|tesla\s+inc)\b/i,
    // Peer Retail / REIT / Oilfield / Timber / Financial Verticals
    /\b(?:home\s+depot|lowe'?s|pro\s+contractor\s+sales|comparable\s+store\s+sales|retail\s+selling\s+sq)\b/i,
    /\b(?:self-?storage|cold-?storage|revpaf|ffo\s+per\s+share|affo\s+per\s+share|same-?store\s+noi|ebitdare)\b/i,
    /\b(?:active\s+rig\s+days|contract\s+drilling|jackup|drillship|schlumberger|halliburton|baker\s+hughes)\b/i,
    /\b(?:sawlog|pulpwood|timberland|lumber\s+mbf)\b/i,
    /\b(?:grocery|supermarket|pharmacy\s+scripts?|restaurant|qsr\b|luxury|handbags?|auto\s+dealership|floorplan)\b/i,
    /\b(?:cet1\b|naic\s+rbc|revpar\b|annual\s+recurring\s+revenue|\barr\b)\b/i,
  ];
  const explicitBannerAero = EXPLICIT_AERO_MRO_ISSUER_OR_TERM_RE.test(bannerLow);
  if (explicitBannerAero) {
    // Allow explicit Aerospace MRO/Engine issuer decks even if they reference a customer airline ("Delta Air Lines") or peer bench ("Lockheed Martin") or "ARR"!
    const primaryNonAeroTitle = /^\s*(?:lockheed|northrop|general\s+dynamics|raytheon|rtx|boeing\s+defense|delta\s+air|united\s+airlines|fluor|medtronic|aercap|asml)/i.test(
      bannerLow,
    );
    return primaryNonAeroTitle;
  }
  return NON_AERO_PATTERNS.some((re) => re.test(combined));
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

function buildRowPctPointsMap(periods: Array<{ fields: Map<FieldKey, RawCellEntry> }>): Map<FieldKey, boolean> {
  const map = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "AFTERMARKET_MIX_PCT",
    "LTSA_PCT_REV",
    "GROSS_MARGIN_PCT",
    "RD_INTENSITY_PCT",
    "OP_MARGIN_PCT",
    "ADJ_EBITDA_MARGIN_PCT",
    "AFTERMARKET_MARGIN_PCT",
    "FCF_CONV_PCT",
    "ROIC_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > (pk === "FCF_CONV_PCT" ? 3.0 : 1.0)) {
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
    if (isNonAeroMroSheet(bannerText, corpus)) continue;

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
      formulaErrors: [] as Array<{ label: string; raw: string; ref: AeroMroAuditRef }>,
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
          /\b(?:fleet|installed\s+base|shop\s+visits?|flying\s+hours?|efh|deliveries|headcount|units?)\b/i.test(label) &&
          !detectCurrencyFromText(label);
        if (!isVolHeader) {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) currentSectionScale = secScale;
        }
        continue;
      }

      const cls = classifyAeroMroRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal } = cls;
      if (isStrongSignal) strongSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale) ??
        (!VOLUME_OR_UNIT_KEYS.has(key) && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: AeroMroAuditRef = { sheet: sheet.name, address: cell.addr, label };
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
            pb.formulaErrors.push({
              label,
              raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`,
              ref,
            });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }

    const hasExplicitTitle = EXPLICIT_AERO_MRO_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectAeroMroSubsector(bannerText, corpus),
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
  const bannerText = bannerParts.join("\n");
  const fullText = allParts.join("\n");
  if (!fullText || isNonAeroMroSheet(bannerText, fullText)) return [];
  if (!EXPLICIT_AERO_MRO_ISSUER_OR_TERM_RE.test(fullText)) return [];

  const moneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: AeroMroAuditRef }> }>();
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
      const cls = classifyAeroMroRow(row.label);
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
        const ref: AeroMroAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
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
        const existing = pb.fields.get(cls.key);
        const nextEntry: RawCellEntry = {
          value: parsed.value,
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
          const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
          const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
          existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }
  }

  const periods = [...periodMap.values()].sort((a, b) => a.seq - b.seq);
  if (periods.length === 0 || strongSignals < 2) return [];

  return [
    {
      sheetName: "PDF_AeroMRO_Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectAeroMroSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runAerospaceMroEnginesAudit(
  input: AeroMroAuditInput,
  opts?: AeroMroAuditOptions,
): AeroMroAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "aerospace_mro_schedule.xlsx";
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
        subsector: "GENERAL_AEROSPACE_MRO",
        subsectorLabel: formatAeroMroSubsectorLabel("GENERAL_AEROSPACE_MRO"),
      },
      schedule: [],
      checks: [],
      warnings,
    };
  }

  const explicitMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const checks: AeroMroAuditCheck[] = [];
  const schedule: AeroMroPeriodSchedule[] = [];
  let checkIdx = 1;
  const nextId = () => `AERO-${checkIdx++}`;

  const moneyTol = (scale: number, mag: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (explicitMat !== undefined) return Math.max(explicitMat, fpFloor);
    return Math.max(Math.min(scale * 0.5, Math.abs(mag) * 0.005), Math.abs(mag) * 0.001, 1.0);
  };
  const pctTol = (): number => (explicitMat === 0 ? 1e-4 : 0.15);
  const ratioTol = (): number => (explicitMat === 0 ? 1e-4 : 0.05);
  const fleetCountTol = (): number => (explicitMat === 0 ? 1e-6 : 0.5);

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sym = formatAeroMroCurrencySymbol(ccy);
    const pushCheck = (chk: Omit<AeroMroAuditCheck, "id" | "currency">) => {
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
      sched: AeroMroPeriodSchedule;
      begBacklogRef?: AeroMroAuditRef;
      endBacklogRef?: AeroMroAuditRef;
      begFleetRef?: AeroMroAuditRef;
      endFleetRef?: AeroMroAuditRef;
    }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const refsOf = (...keys: FieldKey[]): AeroMroAuditRef[] => {
        const out: AeroMroAuditRef[] = [];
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
          kind: "AERO_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula Error in ${fe.label}`,
          detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluated to ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent ROIC & Leverage proofs.`);
      }

      const aftermarketRevenue = getM("AFTERMARKET_REV");
      const oeRevenue = getM("OE_REV");
      const defensePropulsionRevenue = getM("DEFENSE_PROP_REV");
      const totalRevenue = getM("TOTAL_REV");

      const engineFlyingHours = getU("EFH");
      const revPerEfh = getU("REV_PER_EFH");
      const pbhLtsaRevenue = getM("PBH_LTSA_REV");
      const shopVisits = getU("SHOP_VISITS");
      const revPerShopVisit = getU("REV_PER_SHOP_VISIT");
      const mroOverhaulRevenue = getM("MRO_OVERHAUL_REV");

      const orders = getM("ORDERS");
      const bookToBill = getU("BOOK_TO_BILL");
      const begBacklog = getM("BEG_BACKLOG");
      const backlogFxAdj = getM("BACKLOG_FX_ADJ");
      const endBacklog = getM("END_BACKLOG");

      const begInstalledFleet = getU("BEG_FLEET");
      const engineDeliveries = getU("ENGINE_DELIVERIES");
      const engineRetirements = getU("ENGINE_RETIREMENTS");
      const endInstalledFleet = getU("END_FLEET");

      const begLtsaAsset = getM("BEG_LTSA_ASSET");
      const ltsaAdditions = getM("LTSA_ADDITIONS");
      const ltsaCollections = getM("LTSA_COLLECTIONS");
      const endLtsaAsset = getM("END_LTSA_ASSET");

      const cogs = getM("COGS");
      const grossProfit = getM("GROSS_PROFIT");
      const companyRd = getM("COMPANY_RD");
      const customerRd = getM("CUSTOMER_RD");
      const totalRd = getM("TOTAL_RD");
      const sgaExpense = getM("SGA_EXPENSE");
      const operatingIncome = getM("OP_INCOME");
      const depreciationAmort = getM("DA");
      const ebitdaAdjustments = getM("EBITDA_ADJ");
      const adjEbitda = getM("ADJ_EBITDA");
      const aftermarketOpProfit = getM("AFTERMARKET_OP_PROFIT");

      const operatingCashFlow = getM("CFO");
      const capex = getM("CAPEX");
      const freeCashFlow = getM("FCF");
      const adjNetIncome = getM("ADJ_NET_INCOME");
      const nopat = getM("NOPAT");
      const investedCapital = getM("INVESTED_CAPITAL");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndEquivalents = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getU("NET_DEBT_EBITDA");

      // Strict non-negative physical/aerospace domain guards (retirements may be reported negative e.g. (50) or positive 50!)
      const nonNegPairs: Array<[FieldKey, string, number | undefined, AeroMroAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Aerospace Revenue", totalRevenue, "MONEY"],
        ["AFTERMARKET_REV", "Commercial Aftermarket Revenue", aftermarketRevenue, "MONEY"],
        ["OE_REV", "Commercial OE Revenue", oeRevenue, "MONEY"],
        ["DEFENSE_PROP_REV", "Defense Propulsion Revenue", defensePropulsionRevenue, "MONEY"],
        ["PBH_LTSA_REV", "PBH / LTSA Services Revenue", pbhLtsaRevenue, "MONEY"],
        ["MRO_OVERHAUL_REV", "MRO Overhaul Revenue", mroOverhaulRevenue, "MONEY"],
        ["EFH", "Engine Flying Hours (EFH)", engineFlyingHours, "HOURS"],
        ["REV_PER_EFH", "Revenue per EFH", revPerEfh, "PER_UNIT"],
        ["SHOP_VISITS", "Engine Shop Visits", shopVisits, "COUNT"],
        ["REV_PER_SHOP_VISIT", "Revenue per Shop Visit", revPerShopVisit, "PER_UNIT"],
        ["ORDERS", "Orders", orders, "MONEY"],
        ["BOOK_TO_BILL", "Book-to-Bill Ratio", bookToBill, "RATIO"],
        ["BEG_BACKLOG", "Beginning Backlog", begBacklog, "MONEY"],
        ["END_BACKLOG", "Ending Backlog", endBacklog, "MONEY"],
        ["BEG_FLEET", "Beginning Installed Engine Fleet", begInstalledFleet, "COUNT"],
        ["ENGINE_DELIVERIES", "Engine Deliveries", engineDeliveries, "COUNT"],
        ["END_FLEET", "Ending Installed Engine Fleet", endInstalledFleet, "COUNT"],
        ["CASH", "Cash & Cash Equivalents", cashAndEquivalents, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "AERO_DOMAIN_PROOF",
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
      const expAmMix = aftermarketRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (aftermarketRevenue / totalRevenue) * 100 : undefined;
      const aftermarketMixPct = getP("AFTERMARKET_MIX_PCT", expAmMix);
      const expLtsaPct =
        pb.ann > 0 && endLtsaAsset !== undefined && totalRevenue && totalRevenue > 0
          ? (endLtsaAsset / (totalRevenue * pb.ann)) * 100
          : undefined;
      const ltsaPctOfRev = getP("LTSA_PCT_REV", expLtsaPct);
      const expGmPct = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGmPct);
      const rdBasis = companyRd ?? totalRd;
      const expRdPct = rdBasis !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(rdBasis) / totalRevenue) * 100 : undefined;
      const rdIntensityPct = getP("RD_INTENSITY_PCT", expRdPct);
      const expOpMargin = operatingIncome !== undefined && totalRevenue && totalRevenue > 0 ? (operatingIncome / totalRevenue) * 100 : undefined;
      const operatingMarginPct = getP("OP_MARGIN_PCT", expOpMargin);
      const expEbitdaMargin = adjEbitda !== undefined && totalRevenue && totalRevenue > 0 ? (adjEbitda / totalRevenue) * 100 : undefined;
      const adjEbitdaMarginPct = getP("ADJ_EBITDA_MARGIN_PCT", expEbitdaMargin);
      const expAmMargin = aftermarketOpProfit !== undefined && aftermarketRevenue && aftermarketRevenue > 0 ? (aftermarketOpProfit / aftermarketRevenue) * 100 : undefined;
      const aftermarketMarginPct = getP("AFTERMARKET_MARGIN_PCT", expAmMargin);
      const expFcfConvNi = freeCashFlow !== undefined && adjNetIncome && adjNetIncome > 0 ? (freeCashFlow / adjNetIncome) * 100 : undefined;
      const expFcfConvEb = freeCashFlow !== undefined && adjEbitda && adjEbitda > 0 ? (freeCashFlow / adjEbitda) * 100 : undefined;
      const fcfConversionPct = getP("FCF_CONV_PCT", expFcfConvNi ?? expFcfConvEb);

      const prevPeriod = periodSchedulesForTable.find((p) => p.seriesKey === pb.seriesKey && p.seqStep === pb.seqStep - 1);
      const avgIc = investedCapital !== undefined && prevPeriod?.sched.investedCapital !== undefined ? (prevPeriod.sched.investedCapital + investedCapital) / 2 : undefined;
      const expRoicEnd = pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 ? ((nopat * pb.ann) / investedCapital) * 100 : undefined;
      const expRoicAvg = pb.ann > 0 && nopat !== undefined && avgIc && avgIc > 0 ? ((nopat * pb.ann) / avgIc) * 100 : undefined;
      const roicPct = getP("ROIC_PCT", expRoicEnd ?? expRoicAvg);

      // Percentage range domain guards
      if (aftermarketMixPct !== undefined && (aftermarketMixPct < 0 || aftermarketMixPct > 100)) {
        pushCheck({
          kind: "AERO_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Out-of-Range Aftermarket Mix %`,
          detail: `Aftermarket Mix % must lie in [0%, 100%] (reported ${fmtNum(aftermarketMixPct, 2)}%).`,
          expectedValue: aftermarketMixPct < 0 ? 0 : 100,
          actualValue: aftermarketMixPct,
          variance: aftermarketMixPct - (aftermarketMixPct < 0 ? 0 : 100),
          unit: "PCT",
          refs: refsOf("AFTERMARKET_MIX_PCT"),
        });
      }
      if (grossMarginPct !== undefined && grossMarginPct > 100) {
        pushCheck({
          kind: "AERO_DOMAIN_PROOF",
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
      if (aftermarketMarginPct !== undefined && aftermarketMarginPct > 100) {
        pushCheck({
          kind: "AERO_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Aftermarket Margin > 100%`,
          detail: `Aftermarket Operating Margin cannot exceed 100% (reported ${fmtNum(aftermarketMarginPct, 2)}%).`,
          expectedValue: 100,
          actualValue: aftermarketMarginPct,
          variance: aftermarketMarginPct - 100,
          unit: "PCT",
          refs: refsOf("AFTERMARKET_MARGIN_PCT"),
        });
      }
      if (rdIntensityPct !== undefined && (rdIntensityPct < 0 || rdIntensityPct > 100)) {
        pushCheck({
          kind: "AERO_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Out-of-Range R&D Intensity %`,
          detail: `R&D Intensity % must lie in [0%, 100%] (reported ${fmtNum(rdIntensityPct, 2)}%).`,
          expectedValue: rdIntensityPct < 0 ? 0 : 100,
          actualValue: rdIntensityPct,
          variance: rdIntensityPct - (rdIntensityPct < 0 ? 0 : 100),
          unit: "PCT",
          refs: refsOf("RD_INTENSITY_PCT"),
        });
      }

      // 1. AERO_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["AFTERMARKET_REV", "OE_REV", "DEFENSE_PROP_REV"];
      const distinctRevBuckets = revKeys.filter((k) => f.has(k)).length;
      if (totalRevenue !== undefined && distinctRevBuckets >= 2) {
        const expRev = (aftermarketRevenue ?? 0) + (oeRevenue ?? 0) + (defensePropulsionRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Aerospace Revenue Mix Cross-Foot (Aftermarket + OE + Defense)`,
          detail: ok
            ? `Segment revenues sum to ${formatAeroMroMoney(expRev, ccy)}, tying Total Aerospace Revenue ${formatAeroMroMoney(totalRevenue, ccy)}.`
            : `Segment revenues sum to ${formatAeroMroMoney(expRev, ccy)} vs Total Revenue ${formatAeroMroMoney(totalRevenue, ccy)} (variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("AFTERMARKET_REV", "OE_REV", "DEFENSE_PROP_REV", "TOTAL_REV"),
        });
      }
      if (aftermarketRevenue !== undefined && totalRevenue && totalRevenue > 0 && aftermarketMixPct !== undefined) {
        const expAm = (aftermarketRevenue / totalRevenue) * 100;
        const diff = aftermarketMixPct - expAm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "AERO_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Commercial Aftermarket Revenue Mix % Proof`,
          detail: ok
            ? `Aftermarket Mix ${fmtNum(aftermarketMixPct, 1)}% ties to Aftermarket Revenue ÷ Total Revenue (${fmtNum(expAm, 1)}%).`
            : `Reported Aftermarket Mix ${fmtNum(aftermarketMixPct, 1)}% differs from implied ${fmtNum(expAm, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expAm,
          actualValue: aftermarketMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("AFTERMARKET_REV", "TOTAL_REV", "AFTERMARKET_MIX_PCT"),
        });
      }

      // 2. AERO_EFH_SHOP_PROOF
      if (engineFlyingHours !== undefined && engineFlyingHours > 0 && revPerEfh !== undefined && pbhLtsaRevenue !== undefined) {
        const expPbh = engineFlyingHours * revPerEfh;
        const diff = pbhLtsaRevenue - expPbh;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(pbhLtsaRevenue), Math.abs(expPbh)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_EFH_SHOP_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Engine Flying Hours (EFH) × Rate/EFH = PBH/LTSA Revenue`,
          detail: ok
            ? `${fmtNum(engineFlyingHours / 1e6, 2)}M EFH × ${sym}${fmtNum(revPerEfh, 2)}/hr = ${formatAeroMroMoney(expPbh, ccy)}, tying PBH/LTSA Revenue.`
            : `EFH × Rate/EFH (${formatAeroMroMoney(expPbh, ccy)}) differs from PBH/LTSA Revenue (${formatAeroMroMoney(pbhLtsaRevenue, ccy)}, variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expPbh,
          actualValue: pbhLtsaRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("EFH", "REV_PER_EFH", "PBH_LTSA_REV"),
        });
      }
      if (shopVisits !== undefined && shopVisits > 0 && revPerShopVisit !== undefined && mroOverhaulRevenue !== undefined) {
        const expMro = shopVisits * revPerShopVisit;
        const diff = mroOverhaulRevenue - expMro;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(mroOverhaulRevenue), Math.abs(expMro)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_EFH_SHOP_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Engine Shop Visits × Rev/Visit = MRO Overhaul Revenue`,
          detail: ok
            ? `${fmtNum(shopVisits, 0)} shop visits × ${formatAeroMroMoney(revPerShopVisit, ccy)}/visit = ${formatAeroMroMoney(expMro, ccy)}, tying MRO Revenue.`
            : `Shop Visits × Rev/Visit (${formatAeroMroMoney(expMro, ccy)}) differs from MRO Revenue (${formatAeroMroMoney(mroOverhaulRevenue, ccy)}, variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expMro,
          actualValue: mroOverhaulRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("SHOP_VISITS", "REV_PER_SHOP_VISIT", "MRO_OVERHAUL_REV"),
        });
      }

      // 3. AERO_ORDERS_BTB_PROOF
      if (orders !== undefined && totalRevenue && totalRevenue > 0 && bookToBill !== undefined) {
        const expBtb = orders / totalRevenue;
        const diff = bookToBill - expBtb;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "AERO_ORDERS_BTB_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Ratio (Orders ÷ Revenue) Proof`,
          detail: ok
            ? `Book-to-Bill ${fmtNum(bookToBill, 2)}× ties to Orders ÷ Revenue (${fmtNum(expBtb, 2)}×).`
            : `Reported Book-to-Bill ${fmtNum(bookToBill, 2)}× differs from implied ${fmtNum(expBtb, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expBtb,
          actualValue: bookToBill,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("ORDERS", "TOTAL_REV", "BOOK_TO_BILL"),
        });
      }
      if (begBacklog !== undefined && orders !== undefined && totalRevenue !== undefined && endBacklog !== undefined) {
        const expEndBl = begBacklog + orders - totalRevenue + (backlogFxAdj ?? 0);
        const diff = endBacklog - expEndBl;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endBacklog), Math.abs(expEndBl)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_ORDERS_BTB_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Aerospace Backlog Rollforward (Beg + Orders − Revenue)`,
          detail: ok
            ? `Ending Backlog ${formatAeroMroMoney(endBacklog, ccy)} ties to Beg + Orders − Revenue${backlogFxAdj ? " + FX/Adj" : ""} (${formatAeroMroMoney(expEndBl, ccy)}).`
            : `Reported Ending Backlog ${formatAeroMroMoney(endBacklog, ccy)} differs from rollforward ${formatAeroMroMoney(expEndBl, ccy)} (variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expEndBl,
          actualValue: endBacklog,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_BACKLOG", "ORDERS", "TOTAL_REV", "BACKLOG_FX_ADJ", "END_BACKLOG"),
        });
      }

      // 5. AERO_INSTALLED_BASE_ROLLFORWARD_PROOF
      if (begInstalledFleet !== undefined && endInstalledFleet !== undefined && (engineDeliveries !== undefined || engineRetirements !== undefined)) {
        const expEndFl = begInstalledFleet + (engineDeliveries ?? 0) - Math.abs(engineRetirements ?? 0);
        const diff = endInstalledFleet - expEndFl;
        const ok = Math.abs(diff) <= fleetCountTol();
        pushCheck({
          kind: "AERO_INSTALLED_BASE_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Installed Engine Fleet Rollforward`,
          detail: ok
            ? `Beg Fleet (${fmtNum(begInstalledFleet, 0)}) + Deliveries (${fmtNum(engineDeliveries ?? 0, 0)}) − Retirements (${fmtNum(Math.abs(engineRetirements ?? 0), 0)}) = Ending (${fmtNum(endInstalledFleet, 0)}).`
            : `Implied Ending Fleet (${fmtNum(expEndFl, 0)}) differs from reported (${fmtNum(endInstalledFleet, 0)}) by ${fmtNum(diff, 1)}.`,
          expectedValue: expEndFl,
          actualValue: endInstalledFleet,
          variance: diff,
          unit: "COUNT",
          refs: refsOf("BEG_FLEET", "ENGINE_DELIVERIES", "ENGINE_RETIREMENTS", "END_FLEET"),
        });
      }

      // 7. AERO_LTSA_CONTRACT_PROOF
      if (begLtsaAsset !== undefined && endLtsaAsset !== undefined && (ltsaAdditions !== undefined || ltsaCollections !== undefined)) {
        const expEndLtsa = begLtsaAsset + (ltsaAdditions ?? 0) - Math.abs(ltsaCollections ?? 0);
        const diff = endLtsaAsset - expEndLtsa;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endLtsaAsset), Math.abs(expEndLtsa)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_LTSA_CONTRACT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: LTSA Net Contract Asset Rollforward (ASC 606)`,
          detail: ok
            ? `Ending LTSA Asset ${formatAeroMroMoney(endLtsaAsset, ccy)} ties to Beg + Additions − Collections (${formatAeroMroMoney(expEndLtsa, ccy)}).`
            : `Reported Ending LTSA Asset ${formatAeroMroMoney(endLtsaAsset, ccy)} differs from rollforward ${formatAeroMroMoney(expEndLtsa, ccy)} (variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expEndLtsa,
          actualValue: endLtsaAsset,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_LTSA_ASSET", "LTSA_ADDITIONS", "LTSA_COLLECTIONS", "END_LTSA_ASSET"),
        });
      }
      if (pb.ann > 0 && endLtsaAsset !== undefined && totalRevenue && totalRevenue > 0 && ltsaPctOfRev !== undefined) {
        const expLp = (endLtsaAsset / (totalRevenue * pb.ann)) * 100;
        const diff = ltsaPctOfRev - expLp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "AERO_LTSA_CONTRACT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: LTSA Contract Asset % of Annualized Revenue Proof`,
          detail: ok
            ? `LTSA Contract Asset ${fmtNum(ltsaPctOfRev, 1)}% of annualized revenue matches Ending LTSA ÷ Annualized Revenue (${fmtNum(expLp, 1)}%).`
            : `Reported LTSA % of Revenue ${fmtNum(ltsaPctOfRev, 1)}% differs from implied ${fmtNum(expLp, 1)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expLp,
          actualValue: ltsaPctOfRev,
          variance: diff,
          unit: "PCT",
          refs: refsOf("END_LTSA_ASSET", "TOTAL_REV", "LTSA_PCT_REV"),
        });
      }

      // 8. AERO_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(cogs);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit Cross-Foot (Revenue − COGS)`,
          detail: ok
            ? `Gross Profit ${formatAeroMroMoney(grossProfit, ccy)} ties to Revenue − Cost of Sales (${formatAeroMroMoney(expGp, ccy)}).`
            : `Reported Gross Profit ${formatAeroMroMoney(grossProfit, ccy)} differs from implied ${formatAeroMroMoney(expGp, ccy)} (variance ${formatAeroMroMoney(diff, ccy)}).`,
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
          kind: "AERO_GROSS_MARGIN_PROOF",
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

      // 9. AERO_RD_INTENSITY_PROOF
      if (companyRd !== undefined && customerRd !== undefined && totalRd !== undefined) {
        const expTrd = Math.abs(companyRd) + Math.abs(customerRd);
        const diff = Math.abs(totalRd) - expTrd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRd), expTrd));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_RD_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Total R&D Cross-Foot (Company-Funded + Customer-Funded)`,
          detail: ok
            ? `Total R&D ${formatAeroMroMoney(Math.abs(totalRd), ccy)} ties to Company-Funded + Customer-Funded R&D (${formatAeroMroMoney(expTrd, ccy)}).`
            : `Reported Total R&D ${formatAeroMroMoney(Math.abs(totalRd), ccy)} differs from sum ${formatAeroMroMoney(expTrd, ccy)} (variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expTrd,
          actualValue: Math.abs(totalRd),
          variance: diff,
          unit: "MONEY",
          refs: refsOf("COMPANY_RD", "CUSTOMER_RD", "TOTAL_RD"),
        });
      }
      if (rdBasis !== undefined && totalRevenue && totalRevenue > 0 && rdIntensityPct !== undefined) {
        const expRdi = (Math.abs(rdBasis) / totalRevenue) * 100;
        const diff = rdIntensityPct - expRdi;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "AERO_RD_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: R&D Intensity % of Revenue Proof`,
          detail: ok
            ? `R&D Intensity ${fmtNum(rdIntensityPct, 2)}% ties to R&D ÷ Revenue (${fmtNum(expRdi, 2)}%).`
            : `Reported R&D Intensity ${fmtNum(rdIntensityPct, 2)}% differs from implied ${fmtNum(expRdi, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expRdi,
          actualValue: rdIntensityPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("COMPANY_RD", "TOTAL_RD", "TOTAL_REV", "RD_INTENSITY_PCT"),
        });
      }

      // 10. AERO_OP_PROFIT_PROOF (RT102-06: when R&D is reported, NEVER silently drop R&D to hide an unfooted EBIT plug!)
      if (grossProfit !== undefined && sgaExpense !== undefined && operatingIncome !== undefined) {
        const hasRdRow = companyRd !== undefined || totalRd !== undefined;
        const rdDed = hasRdRow ? Math.abs(companyRd ?? totalRd ?? 0) : 0;
        const bestExp = grossProfit - rdDed - Math.abs(sgaExpense);
        const diff = operatingIncome - bestExp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(operatingIncome), Math.abs(bestExp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_OP_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating Income (EBIT) Bridge`,
          detail: ok
            ? `Operating Income ${formatAeroMroMoney(operatingIncome, ccy)} ties to Gross Profit − ${hasRdRow && rdDed > 0 ? "R&D − " : ""}SG&A (${formatAeroMroMoney(bestExp, ccy)}).`
            : `Reported Operating Income ${formatAeroMroMoney(operatingIncome, ccy)} differs from bridge ${formatAeroMroMoney(bestExp, ccy)} (variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: bestExp,
          actualValue: operatingIncome,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("GROSS_PROFIT", "COMPANY_RD", "TOTAL_RD", "SGA_EXPENSE", "OP_INCOME"),
        });
      }
      if (operatingIncome !== undefined && totalRevenue && totalRevenue > 0 && operatingMarginPct !== undefined) {
        const expOm = (operatingIncome / totalRevenue) * 100;
        const diff = operatingMarginPct - expOm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "AERO_OP_PROFIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Operating (EBIT) Margin % Proof`,
          detail: ok
            ? `Operating Margin ${fmtNum(operatingMarginPct, 2)}% ties to EBIT ÷ Revenue (${fmtNum(expOm, 2)}%).`
            : `Reported Operating Margin ${fmtNum(operatingMarginPct, 2)}% differs from implied ${fmtNum(expOm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expOm,
          actualValue: operatingMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("OP_INCOME", "TOTAL_REV", "OP_MARGIN_PCT"),
        });
      }

      // 11. AERO_EBITDA_BRIDGE_PROOF
      if (operatingIncome !== undefined && adjEbitda !== undefined && (depreciationAmort !== undefined || ebitdaAdjustments !== undefined)) {
        const expEb = operatingIncome + Math.abs(depreciationAmort ?? 0) + (ebitdaAdjustments ?? 0);
        const diff = adjEbitda - expEb;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(adjEbitda), Math.abs(expEb)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Bridge (EBIT + D&A + Adj)`,
          detail: ok
            ? `Adjusted EBITDA ${formatAeroMroMoney(adjEbitda, ccy)} ties to EBIT + D&A${ebitdaAdjustments ? " + Adj" : ""} (${formatAeroMroMoney(expEb, ccy)}).`
            : `Reported Adjusted EBITDA ${formatAeroMroMoney(adjEbitda, ccy)} differs from bridge ${formatAeroMroMoney(expEb, ccy)} (variance ${formatAeroMroMoney(diff, ccy)}).`,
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
          kind: "AERO_EBITDA_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adjusted EBITDA Margin % Proof`,
          detail: ok
            ? `Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% ties to Adj. EBITDA ÷ Revenue (${fmtNum(expEm, 2)}%).`
            : `Reported Adj. EBITDA Margin ${fmtNum(adjEbitdaMarginPct, 2)}% differs from implied ${fmtNum(expEm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expEm,
          actualValue: adjEbitdaMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA", "TOTAL_REV", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 12. AERO_AFTERMARKET_MARGIN_PROOF
      if (aftermarketOpProfit !== undefined && aftermarketRevenue && aftermarketRevenue > 0 && aftermarketMarginPct !== undefined) {
        const expAmm = (aftermarketOpProfit / aftermarketRevenue) * 100;
        const diff = aftermarketMarginPct - expAmm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "AERO_AFTERMARKET_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Commercial Aftermarket Operating Margin % Proof`,
          detail: ok
            ? `Aftermarket Margin ${fmtNum(aftermarketMarginPct, 2)}% ties to Aftermarket Profit ÷ Aftermarket Revenue (${fmtNum(expAmm, 2)}%).`
            : `Reported Aftermarket Margin ${fmtNum(aftermarketMarginPct, 2)}% differs from implied ${fmtNum(expAmm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expAmm,
          actualValue: aftermarketMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("AFTERMARKET_OP_PROFIT", "AFTERMARKET_REV", "AFTERMARKET_MARGIN_PCT"),
        });
      }

      // 13. AERO_FCF_CONV_PROOF
      if (operatingCashFlow !== undefined && capex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(capex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_FCF_CONV_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Cross-Foot`,
          detail: ok
            ? `Free Cash Flow ${formatAeroMroMoney(freeCashFlow, ccy)} ties to CFO − CapEx (${formatAeroMroMoney(expFcf, ccy)}).`
            : `Reported FCF ${formatAeroMroMoney(freeCashFlow, ccy)} differs from CFO − CapEx (${formatAeroMroMoney(expFcf, ccy)}, variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "CAPEX", "FCF"),
        });
      }
      if (freeCashFlow !== undefined && fcfConversionPct !== undefined && (expFcfConvNi !== undefined || expFcfConvEb !== undefined)) {
        const chosenFcfExp =
          expFcfConvNi !== undefined && expFcfConvEb !== undefined
            ? Math.abs(fcfConversionPct - expFcfConvNi) <= Math.abs(fcfConversionPct - expFcfConvEb)
              ? expFcfConvNi
              : expFcfConvEb
            : (expFcfConvNi ?? expFcfConvEb)!;
        const basisLabel = chosenFcfExp === expFcfConvNi ? "Adj. Net Income" : "Adj. EBITDA";
        const diff = fcfConversionPct - chosenFcfExp;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "AERO_FCF_CONV_PROOF",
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
          refs: refsOf("FCF", "ADJ_NET_INCOME", "ADJ_EBITDA", "FCF_CONV_PCT"),
        });
      }

      // 14. AERO_ROIC_PROOF
      if (pb.ann > 0 && nopat !== undefined && investedCapital && investedCapital > 0 && roicPct !== undefined) {
        const chosenRoic =
          expRoicAvg !== undefined && expRoicEnd !== undefined && Math.abs(roicPct - expRoicAvg) < Math.abs(roicPct - expRoicEnd)
            ? expRoicAvg
            : expRoicEnd!;
        const diff = roicPct - chosenRoic;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "AERO_ROIC_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Return on Invested Capital (ROIC) Proof`,
          detail: ok
            ? `ROIC ${fmtNum(roicPct, 2)}% matches Annualized NOPAT ÷ Invested Capital (${fmtNum(chosenRoic, 2)}%).`
            : `Reported ROIC ${fmtNum(roicPct, 2)}% differs from implied ${fmtNum(chosenRoic, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: chosenRoic,
          actualValue: roicPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("NOPAT", "INVESTED_CAPITAL", "ROIC_PCT"),
        });
      }

      // 15. AERO_NET_DEBT_PROOF
      if (totalDebt !== undefined && cashAndEquivalents !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndEquivalents;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "AERO_NET_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt Cross-Foot (Total Debt − Cash)`,
          detail: ok
            ? `Net Debt ${formatAeroMroMoney(netDebt, ccy)} ties to Total Debt − Cash (${formatAeroMroMoney(expNd, ccy)}).`
            : `Reported Net Debt ${formatAeroMroMoney(netDebt, ccy)} differs from Total Debt − Cash (${formatAeroMroMoney(expNd, ccy)}, variance ${formatAeroMroMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }

      // 16. AERO_LEVERAGE_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndEquivalents !== undefined ? totalDebt - cashAndEquivalents : undefined);
      if (pb.ann > 0 && effNetDebt !== undefined && adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt > 0 && netDebtToEbitda !== undefined && netDebtToEbitda >= 0) {
        pushCheck({
          kind: "AERO_LEVERAGE_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Positive Net Leverage with Non-Positive Adj. EBITDA`,
          detail: `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× is invalid when Net Debt is positive (${formatAeroMroMoney(effNetDebt, ccy)}) and Adj. EBITDA is non-positive (${formatAeroMroMoney(adjEbitda, ccy)}).`,
          expectedValue: undefined,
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
          kind: "AERO_LEVERAGE_PROOF",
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
      const effBtb = bookToBill ?? (orders !== undefined && totalRevenue && totalRevenue > 0 ? orders / totalRevenue : undefined);
      if (effBtb !== undefined && effBtb < 1.0) {
        pushCheck({
          kind: "AERO_WATCH_BOOK_TO_BILL",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Book-to-Bill Below 1.00× (Backlog Contraction)`,
          detail: `Book-to-Bill ${fmtNum(effBtb, 2)}× is below 1.00× parity — monitor airline shop-visit deferrals and OE build-rate slips.`,
          expectedValue: 1.0,
          actualValue: effBtb,
          variance: effBtb - 1.0,
          unit: "RATIO",
          refs: refsOf("BOOK_TO_BILL", "ORDERS", "TOTAL_REV"),
        });
      }

      const effAmMix = aftermarketMixPct ?? expAmMix;
      const amFloor = tbl.subsector === "AVIONICS_MRO_SERVICES" ? 30.0 : 40.0;
      if (effAmMix !== undefined && effAmMix < amFloor) {
        pushCheck({
          kind: "AERO_WATCH_AFTERMARKET_MIX",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Low Commercial Aftermarket Mix (< ${amFloor.toFixed(0)}%)`,
          detail: `Aftermarket Mix ${fmtNum(effAmMix, 1)}% is below the ${amFloor.toFixed(0)}% ${formatAeroMroSubsectorLabel(tbl.subsector)} threshold — higher negative-margin OE delivery dilution.`,
          expectedValue: amFloor,
          actualValue: effAmMix,
          variance: effAmMix - amFloor,
          unit: "PCT",
          refs: refsOf("AFTERMARKET_MIX_PCT", "AFTERMARKET_REV", "TOTAL_REV"),
        });
      }

      const effEbMargin = adjEbitdaMarginPct ?? expEbitdaMargin;
      const ebFloor =
        tbl.subsector === "HIGH_MARGIN_PROPRIETARY_AFTERMARKET"
          ? 35.0
          : tbl.subsector === "AVIONICS_MRO_SERVICES"
            ? 15.0
            : 20.0;
      if (effEbMargin !== undefined && effEbMargin < ebFloor) {
        pushCheck({
          kind: "AERO_WATCH_EBITDA_MARGIN",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Adj. EBITDA Margin Compression (< ${ebFloor.toFixed(0)}%)`,
          detail: `Adj. EBITDA Margin ${fmtNum(effEbMargin, 1)}% is below the ${ebFloor.toFixed(0)}% ${formatAeroMroSubsectorLabel(tbl.subsector)} peer hurdle.`,
          expectedValue: ebFloor,
          actualValue: effEbMargin,
          variance: effEbMargin - ebFloor,
          unit: "PCT",
          refs: refsOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "TOTAL_REV"),
        });
      }

      const fcfConvUsesEbitda =
        fcfConversionPct !== undefined &&
        expFcfConvEb !== undefined &&
        (expFcfConvNi === undefined || Math.abs(fcfConversionPct - expFcfConvEb) < Math.abs(fcfConversionPct - expFcfConvNi));
      const effFcfConv = fcfConversionPct ?? expFcfConvNi ?? expFcfConvEb;
      const fcfConvFloor = fcfConvUsesEbitda || (expFcfConvNi === undefined && expFcfConvEb !== undefined) ? 45.0 : 70.0;
      const fcfConvBasisName = fcfConvFloor === 45.0 ? "Adj. EBITDA" : "Adj. Net Income";
      if (effFcfConv !== undefined && effFcfConv < fcfConvFloor) {
        pushCheck({
          kind: "AERO_WATCH_FCF_CONV",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Weak FCF Conversion (< ${fcfConvFloor.toFixed(0)}% of ${fcfConvBasisName})`,
          detail: `FCF Conversion ${fmtNum(effFcfConv, 1)}% is below the ${fcfConvFloor.toFixed(0)}% (${fcfConvBasisName} basis) hurdle — inspect LTSA contract asset build, parts inventory bottlenecks, or shop-visit cash lag.`,
          expectedValue: fcfConvFloor,
          actualValue: effFcfConv,
          variance: effFcfConv - fcfConvFloor,
          unit: "PCT",
          refs: refsOf("FCF_CONV_PCT", "FCF", "ADJ_NET_INCOME", "ADJ_EBITDA"),
        });
      }

      const effLev =
        netDebtToEbitda ??
        (pb.ann > 0 && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 ? effNetDebt / (adjEbitda * pb.ann) : undefined);
      const levCap = tbl.subsector === "HIGH_MARGIN_PROPRIETARY_AFTERMARKET" ? 6.0 : 3.5;
      if ((effLev !== undefined && effLev > levCap) || (adjEbitda !== undefined && adjEbitda <= 0 && effNetDebt !== undefined && effNetDebt > 0)) {
        pushCheck({
          kind: "AERO_WATCH_LEVERAGE",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Aerospace Net Leverage (> ${levCap.toFixed(1)}×)`,
          detail:
            effLev !== undefined
              ? `Net Debt / Adj. EBITDA ${fmtNum(effLev, 2)}× exceeds the ${levCap.toFixed(1)}× ${formatAeroMroSubsectorLabel(tbl.subsector)} watch ceiling.`
              : `Positive Net Debt (${formatAeroMroMoney(effNetDebt!, ccy)}) with non-positive Adj. EBITDA.`,
          expectedValue: levCap,
          actualValue: effLev,
          variance: effLev !== undefined ? effLev - levCap : undefined,
          unit: "RATIO",
          refs: refsOf("NET_DEBT_EBITDA", "NET_DEBT", "ADJ_EBITDA"),
        });
      }

      const sched: AeroMroPeriodSchedule = {
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        aftermarketRevenue,
        oeRevenue,
        defensePropulsionRevenue,
        totalRevenue,
        aftermarketMixPct: effAmMix,
        engineFlyingHours,
        revPerEfh,
        pbhLtsaRevenue,
        shopVisits,
        revPerShopVisit,
        mroOverhaulRevenue,
        orders,
        bookToBill: effBtb,
        begBacklog,
        backlogFxAdj,
        endBacklog,
        begInstalledFleet,
        engineDeliveries,
        engineRetirements,
        endInstalledFleet,
        begLtsaAsset,
        ltsaAdditions,
        ltsaCollections,
        endLtsaAsset,
        ltsaPctOfRev: ltsaPctOfRev ?? expLtsaPct,
        cogs,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGmPct,
        companyRd,
        customerRd,
        totalRd,
        rdIntensityPct: rdIntensityPct ?? expRdPct,
        sgaExpense,
        operatingIncome,
        operatingMarginPct: operatingMarginPct ?? expOpMargin,
        depreciationAmort,
        ebitdaAdjustments,
        adjEbitda,
        adjEbitdaMarginPct: effEbMargin,
        aftermarketOpProfit,
        aftermarketMarginPct: aftermarketMarginPct ?? expAmMargin,
        operatingCashFlow,
        capex,
        freeCashFlow,
        adjNetIncome,
        fcfConversionPct: effFcfConv,
        nopat,
        investedCapital,
        roicPct: roicPct ?? expRoicEnd ?? expRoicAvg,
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
        begFleetRef: f.get("BEG_FLEET")?.ref,
        endFleetRef: f.get("END_FLEET")?.ref,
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
            kind: "AERO_BACKLOG_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Backlog Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Backlog (${formatAeroMroMoney(curr.sched.begBacklog, ccy)}) matches ${prev.sched.period} Ending Backlog (${formatAeroMroMoney(prev.sched.endBacklog, ccy)}).`
              : `${curr.sched.period} Beginning Backlog (${formatAeroMroMoney(curr.sched.begBacklog, ccy)}) breaks from ${prev.sched.period} Ending (${formatAeroMroMoney(prev.sched.endBacklog, ccy)}, variance ${formatAeroMroMoney(diff, ccy)}).`,
            expectedValue: prev.sched.endBacklog,
            actualValue: curr.sched.begBacklog,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endBacklogRef, curr.begBacklogRef].filter((r): r is AeroMroAuditRef => Boolean(r)),
          });
        }
        if (prev.sched.endInstalledFleet !== undefined && curr.sched.begInstalledFleet !== undefined) {
          const diff = curr.sched.begInstalledFleet - prev.sched.endInstalledFleet;
          const ok = Math.abs(diff) <= fleetCountTol();
          pushCheck({
            kind: "AERO_INSTALLED_BASE_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.sched.period,
            title: `${curr.sched.period}: Installed Engine Fleet Carryforward (${prev.sched.period} End -> ${curr.sched.period} Beg)`,
            detail: ok
              ? `${curr.sched.period} Beginning Fleet (${fmtNum(curr.sched.begInstalledFleet, 0)}) matches ${prev.sched.period} Ending Fleet (${fmtNum(prev.sched.endInstalledFleet, 0)}).`
              : `${curr.sched.period} Beginning Fleet (${fmtNum(curr.sched.begInstalledFleet, 0)}) breaks from ${prev.sched.period} Ending (${fmtNum(prev.sched.endInstalledFleet, 0)}, variance ${fmtNum(diff, 1)}).`,
            expectedValue: prev.sched.endInstalledFleet,
            actualValue: curr.sched.begInstalledFleet,
            variance: diff,
            unit: "COUNT",
            refs: [prev.endFleetRef, curr.begFleetRef].filter((r): r is AeroMroAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: AeroMroAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  const primarySheet = latestEntry?.sheetName;
  const primarySub = latestEntry?.subsector ?? tables[0]!.subsector;
  const primaryCcy = latestEntry?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof AeroMroPeriodSchedule>(k: K, sameCcyOnly = false): AeroMroPeriodSchedule[K] | undefined => {
    if (primarySheet) {
      for (let i = globalSorted.length - 1; i >= 0; i--) {
        const s = globalSorted[i]!;
        if (s.sheetName !== primarySheet) continue;
        if (s[k] !== undefined) return s[k];
      }
    }
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
      if (sameCcyOnly && s.currency !== primaryCcy) continue;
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
      subsectorLabel: formatAeroMroSubsectorLabel(primarySub),
      latestTotalRevenue: latestVal("totalRevenue", true),
      latestAftermarketMixPct: latestVal("aftermarketMixPct"),
      latestBookToBill: latestVal("bookToBill"),
      latestEndBacklog: latestVal("endBacklog", true),
      latestEndInstalledFleet: latestVal("endInstalledFleet"),
      latestShopVisits: latestVal("shopVisits"),
      latestEngineFlyingHours: latestVal("engineFlyingHours"),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestRdIntensityPct: latestVal("rdIntensityPct"),
      latestOperatingMarginPct: latestVal("operatingMarginPct"),
      latestAdjEbitdaMarginPct: latestVal("adjEbitdaMarginPct"),
      latestAftermarketMarginPct: latestVal("aftermarketMarginPct"),
      latestFcfConversionPct: latestVal("fcfConversionPct"),
      latestFreeCashFlow: latestVal("freeCashFlow", true),
      latestRoicPct: latestVal("roicPct"),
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

export function renderAerospaceMroAuditMarkdown(report: AeroMroAuditReport, meta?: EngagementMetadata): string {
  const ccy = report.metrics.currency;
  const lines: string[] = [
    `# Crossfoot Aerospace Tier-1 Aftermarket, Jet Engines, Avionics & MRO Audit Memo`,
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
  if (report.metrics.latestTotalRevenue !== undefined) lines.push(`- **Total Aerospace Revenue:** ${formatAeroMroMoney(report.metrics.latestTotalRevenue, ccy)}`);
  if (report.metrics.latestAftermarketMixPct !== undefined) lines.push(`- **Commercial Aftermarket Mix:** ${report.metrics.latestAftermarketMixPct.toFixed(1)}%`);
  if (report.metrics.latestBookToBill !== undefined) lines.push(`- **Book-to-Bill:** ${report.metrics.latestBookToBill.toFixed(2)}×`);
  if (report.metrics.latestEndBacklog !== undefined) lines.push(`- **Ending Backlog:** ${formatAeroMroMoney(report.metrics.latestEndBacklog, ccy)}`);
  if (report.metrics.latestEndInstalledFleet !== undefined) lines.push(`- **Installed Engine Fleet:** ${Math.round(report.metrics.latestEndInstalledFleet).toLocaleString("en-US")}`);
  if (report.metrics.latestAdjEbitdaMarginPct !== undefined) lines.push(`- **Adj. EBITDA Margin:** ${report.metrics.latestAdjEbitdaMarginPct.toFixed(1)}%`);
  if (report.metrics.latestFcfConversionPct !== undefined) lines.push(`- **FCF Conversion:** ${report.metrics.latestFcfConversionPct.toFixed(1)}%`);
  if (report.metrics.latestRoicPct !== undefined) lines.push(`- **ROIC:** ${report.metrics.latestRoicPct.toFixed(1)}%`);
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
