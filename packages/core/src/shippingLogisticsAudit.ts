/**
 * Crossfoot v7.3.0 — Commercial Engine #51 (51-Pillar IC Deal-Room):
 * Institutional Maritime Shipping, Freight Logistics, Class I Rail & Supply Chain Economics Audit Engine!
 *
 * Audits global ocean carriers, tankers/dry bulk, Class I railroads, LTL & parcel logistics models
 * (Maersk, Hapag-Lloyd, ZIM, Frontline, Star Bulk, Union Pacific, CSX, Norfolk Southern,
 * Old Dominion Freight Line, XPO, UPS, FedEx, DHL):
 *  1. Vessel Available Days Bridge: Ownership Days − Drydock / Off-Hire Days = Available Days
 *  2. Fleet Utilization Proof: Operating Days / Available Days = Fleet Utilization %
 *  3. Ocean Shipping TCE Proof: (Voyage Revenue − Voyage Expenses) / Operating Days = TCE Rate ($/day)
 *  4. Daily Vessel OPEX Proof: Vessel Operating Expenses / Ownership Days = Vessel OPEX ($/day)
 *  5. Container TEU Freight Revenue Proof: TEU Volume × Freight Rate ($/TEU) = Container Freight Revenue
 *  6. Bunker Fuel % of Voyage / Freight Revenue Proof: Bunker Fuel Expense / Freight (or Voyage) Revenue
 *  7. Class I Rail RTM Revenue Proof: Revenue Ton-Miles (RTM) × Yield ($/RTM) = Rail Freight Revenue
 *  8. LTL Shipment Revenue Proof: LTL Shipments × Revenue per Shipment = LTL Freight Revenue
 *  9. LTL Hundredweight (CWT) Revenue Proof: Total Weight (CWT) × Revenue per CWT = LTL Freight Revenue
 * 10. Parcel Express Revenue Proof: Total Packages × Revenue per Package = Parcel Revenue
 * 11. Class I Rail / LTL / Parcel Operating Ratio Proof: Operating Expenses / Freight Revenue = Operating Ratio %
 * 12. Operating Ratio ↔ Operating Margin Complement Proof: Operating Ratio % + Operating Margin % = 100.00%
 * 13. Logistics EBITDA Margin Proof: EBITDA / Total Revenue = EBITDA Margin %
 *  + 5 Independent AMBER Institutional Shipping & Logistics Risk Watches:
 *     - LOG_OR_DETERIORATION_WATCH (Operating Ratio > 85.0% — rail/LTL margin squeeze)
 *     - LOG_TCE_BREAKEVEN_WATCH (TCE Rate < Daily Vessel OPEX — cash-burning ocean charter rate)
 *     - LOG_FLEET_UTIL_WATCH (Fleet Utilization < 80.0% — idled vessel / layup risk)
 *     - LOG_BUNKER_SURGE_WATCH (Bunker Fuel > 30.0% of Voyage/Freight Revenue — IMO 2020 fuel lag)
 *     - LOG_DRYDOCK_SPIKE_WATCH (Drydock / Off-Hire Days > 15.0% of Ownership Days — fleet downtime risk)
 */

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxWorkbookModel } from "./types.ts";

export interface LogisticsCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type LogisticsAccountKey =
  | "LOG_AVAIL_DAYS_PROOF"
  | "LOG_FLEET_UTIL_PROOF"
  | "LOG_TCE_RATE_PROOF"
  | "LOG_VESSEL_OPEX_DAY_PROOF"
  | "LOG_TEU_FREIGHT_REV_PROOF"
  | "LOG_BUNKER_SHARE_PROOF"
  | "LOG_RAIL_RTM_REV_PROOF"
  | "LOG_LTL_SHIPMENT_REV_PROOF"
  | "LOG_LTL_CWT_REV_PROOF"
  | "LOG_PARCEL_ADV_REV_PROOF"
  | "LOG_OPERATING_RATIO_PROOF"
  | "LOG_OP_MARGIN_OR_PROOF"
  | "LOG_EBITDA_MARGIN_PROOF"
  | "LOG_OR_DETERIORATION_WATCH"
  | "LOG_TCE_BREAKEVEN_WATCH"
  | "LOG_FLEET_UTIL_WATCH"
  | "LOG_BUNKER_SURGE_WATCH"
  | "LOG_DRYDOCK_SPIKE_WATCH"
  | "OWNERSHIP_DAYS_ERR"
  | "DRYDOCK_DAYS_ERR"
  | "AVAILABLE_DAYS_ERR"
  | "OPERATING_DAYS_ERR"
  | "FLEET_UTIL_ERR"
  | "VOYAGE_REV_ERR"
  | "VOYAGE_EXP_ERR"
  | "TCE_RATE_ERR"
  | "VESSEL_OPEX_ERR"
  | "VESSEL_OPEX_DAY_ERR"
  | "TEU_VOLUME_ERR"
  | "FREIGHT_RATE_TEU_ERR"
  | "CONTAINER_REV_ERR"
  | "BUNKER_EXP_ERR"
  | "BUNKER_SHARE_ERR"
  | "RAIL_RTM_ERR"
  | "RAIL_YIELD_RTM_ERR"
  | "LTL_SHIPMENTS_ERR"
  | "LTL_REV_SHIPMENT_ERR"
  | "LTL_CWT_ERR"
  | "LTL_REV_CWT_ERR"
  | "PARCEL_VOLUME_ERR"
  | "PARCEL_REV_PKG_ERR"
  | "FREIGHT_REV_ERR"
  | "OPERATING_EXP_ERR"
  | "OPERATING_RATIO_ERR"
  | "OP_MARGIN_ERR"
  | "EBITDA_ERR"
  | "EBITDA_MARGIN_ERR";

export interface LogisticsAuditCheck {
  id: string;
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  accountKey: LogisticsAccountKey;
  label: string;
  expected: number | string;
  actual: number | string;
  variance: number;
  unit: "CURRENCY" | "PERCENT" | "DAYS" | "RATE_DAY" | "RATE_UNIT" | "TEXT";
  status: "PASS" | "WARNING" | "FAIL";
  detail: string;
  refs: LogisticsCellRef[];
}

export interface LogisticsPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  moneyTol: number;
  ownershipDays?: number;
  drydockDays?: number;
  availableDays?: number;
  operatingDays?: number;
  fleetUtilizationPct?: number;
  voyageRev?: number;
  voyageExp?: number;
  tceRatePerDay?: number;
  vesselOpex?: number;
  vesselOpexPerDay?: number;
  teuVolume?: number;
  freightRatePerTeu?: number;
  containerUnit?: "TEU" | "FFE";
  containerRev?: number;
  bunkerExp?: number;
  bunkerSharePct?: number;
  railRtm?: number;
  railYieldPerRtm?: number;
  ltlShipments?: number;
  ltlRevPerShipment?: number;
  ltlCwt?: number;
  ltlRevPerCwt?: number;
  parcelVolume?: number;
  parcelRevPerPkg?: number;
  freightRev?: number;
  operatingExp?: number;
  operatingRatioPct?: number;
  opMarginPct?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
}

export interface LogisticsAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestFreightRev?: number;
  latestFreightRevCurrency?: string;
  latestOperatingRatioPct?: number;
  latestTceRatePerDay?: number;
  latestTceRateCurrency?: string;
  latestVesselOpexPerDay?: number;
  latestFreightRatePerTeu?: number;
  latestFreightRateCurrency?: string;
  containerUnit?: "TEU" | "FFE";
  latestFleetUtilizationPct?: number;
  latestBunkerSharePct?: number;
  latestEbitdaMarginPct?: number;
}

export interface LogisticsAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  currency: string;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LogisticsAuditMetrics;
  schedule: LogisticsPeriodSchedule[];
  checks: LogisticsAuditCheck[];
  warnings: string[];
}

export interface LogisticsAuditOptions {
  currency?: string;
  materiality?: number;
}

const EXCEL_ERR_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!)$/i;

export function formatLogisticsMoney(v: number, ccy = "USD"): string {
  const code = ccy.toUpperCase();
  const sym =
    code === "USD"
      ? "$"
      : code === "EUR"
        ? "€"
        : code === "GBP"
          ? "£"
          : code === "JPY"
            ? "¥"
            : code === "KRW"
              ? "₩"
              : code === "CNY" || code === "RMB"
                ? "CN¥"
                : code === "INR"
                  ? "₹"
                  : code === "CAD"
                    ? "C$"
                    : code === "AUD"
                      ? "A$"
                      : code === "BRL"
                        ? "R$"
                        : code === "HKD"
                          ? "HK$"
                          : code === "SGD"
                            ? "S$"
                            : `${code} `;
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const isZeroDec = code === "JPY" || code === "KRW";
  if (abs < (isZeroDec ? 0.5 : 0.00005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  if (!isZeroDec && abs < 1) return `${sign}${sym}${abs.toFixed(4)}`;
  return `${sign}${sym}${abs.toFixed(isZeroDec ? 0 : 2)}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function cellEffectiveValue(cell: XlsxCellModel | undefined): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined) return cell.evaluatedValue;
  return cell.cachedValue;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "string") {
    const t = eff.trim().toUpperCase();
    if (EXCEL_ERR_RE.test(t)) return t;
  }
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") {
    return typeof eff === "string" && eff.trim() ? eff.trim().toUpperCase() : "#VALUE!";
  }
  return null;
}

function inferCurrencyFromText(text: string): string | undefined {
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(text)) return "CNY";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bKRW\b|₩/.test(text)) return "KRW";
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bDKK\b/i.test(text)) return "DKK";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bHKD\b|HK\$/i.test(text)) return "HKD";
  if (/\bNZD\b|NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|MX\$/i.test(text)) return "MXN";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(text)) return "SGD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(text)) return "BRL";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(text)) return "AUD";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bUSD\b|US\$|\$/i.test(text)) return "USD";
  return undefined;
}

const CCY_TOK = "(?:(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)";

function inferMoneyScaleFromText(text: string): number | undefined {
  // RT63-01 & RT63-03: Strip volume-qualified scale phrases (incl. 000s) AND per-1,000/thousand denominators so they never spoof money scale!
  const cleaned = text
    .replace(
      /\b(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?|tonnage|containers?|units?)\s+(?:in\s+)?(?:billions?|millions?|thousands?|'?000s?|[kmb]|mm|actual|exact|ones|unscaled)\b/gi,
      " ",
    )
    .replace(/(?:\/|\bper\s+)(?:1,?000,?000|1,?000|thousands?|millions?|billions?)\b/gi, " ");
  const perUnitOpt = "(?:\\s*\\/\\s*[A-Za-z0-9_-]+)?";
  if (
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(?:actual|exact|unscaled|ones)${perUnitOpt}\\s*\\)`, "i").test(cleaned) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s+in\\s+(?:actual|exact|unscaled|ones)\\b`, "i").test(cleaned)
  ) {
    return 1;
  }
  if (
    /\bin\s+billions?\b/i.test(cleaned) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?billions?\\b`, "i").test(cleaned) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:billions?|B)${perUnitOpt}\\s*\\)`, "i").test(cleaned) ||
    /\b(?:USD|EUR|GBP|CHF|DKK|NOK|JPY|KRW|CNY|CAD|AUD|INR)\s+B\b/i.test(cleaned)
  ) {
    return 1e9;
  }
  if (
    /\bin\s+millions?\b/i.test(cleaned) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?millions?\\b`, "i").test(cleaned) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:millions?|M|MM)${perUnitOpt}\\s*\\)`, "i").test(cleaned) ||
    /\b(?:USD|EUR|GBP|CHF|DKK|NOK|JPY|KRW|CNY|CAD|AUD|INR)\s+M\b/i.test(cleaned)
  ) {
    return 1e6;
  }
  if (
    /\bin\s+thousands?\b|\bin\s+'?000s?\b|\(\s*'?000s?\s*\)/i.test(cleaned) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?(?:thousands?|'?000s?)\\b`, "i").test(cleaned) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:thousands?|K|'?000s?)${perUnitOpt}\\s*\\)`, "i").test(cleaned) ||
    /\b(?:USD|EUR|GBP|CHF|DKK|NOK|JPY|KRW|CNY|CAD|AUD|INR)\s+K\b/i.test(cleaned)
  ) {
    return 1e3;
  }
  return undefined;
}

function inferVolumeScaleFromText(text: string, opts?: { sectionMode?: boolean }): number | undefined {
  if (/\b(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?|tonnage|containers?)\s+in\s+(?:billions?|b)\b/i.test(text)) return 1e9;
  if (/\b(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?|tonnage|containers?)\s+in\s+(?:millions?|m|mm)\b/i.test(text)) return 1e6;
  if (/\b(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?|tonnage|containers?)\s+in\s+(?:thousands?|'?000s?|k)\b/i.test(text)) return 1e3;
  if (/\b(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?|tonnage|containers?)\s+(?:in\s+)?(?:actual|exact|ones|unscaled)\b/i.test(text)) return 1;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:billions?|b)\s+(?:of\s+)?(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?)\s*\)/i.test(text)) return 1e9;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:millions?|m|mm)\s+(?:of\s+)?(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?)\s*\)/i.test(text)) return 1e6;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:thousands?|k|'?000s?)\s+(?:of\s+)?(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?)\s*\)/i.test(text)) return 1e3;

  if (opts?.sectionMode) {
    const hasVolCue = /\b(?:teus?|ffes?|rtms?|ton[- ]?miles?|shipments?|packages?|cwt|tons?|tonnage|volume|containers?|fleet|vessel\s+days)\b/i.test(text);
    const hasMoneyCue =
      /\b(?:revenues?|expenses?|opex|ebitda|margin|bunker|financials?|income)\b/i.test(text) ||
      new RegExp(CCY_TOK, "i").test(text);
    const hasSharedAmpersand = hasVolCue && hasMoneyCue && /\b(?:&|and)\b/i.test(text) && !new RegExp(CCY_TOK, "i").test(text);
    if (!hasVolCue || (hasMoneyCue && !hasSharedAmpersand)) return undefined;
  }
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:billions?|b)\s*\)/i.test(text)) return 1e9;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:millions?|m|mm)\s*\)/i.test(text)) return 1e6;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:thousands?|k|'?000s?)\s*\)/i.test(text)) return 1e3;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:actual|exact|ones|unscaled)\s*\)/i.test(text)) return 1;
  return undefined;
}

function stripNumFmtLiterals(nf: string): string {
  return nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
}

function cellHasRealPercentFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.numFmt) return stripNumFmtLiterals(cell.numFmt).includes("%");
  return Boolean(cell.isPercentFmt);
}

function parseNumericWithCurrency(
  cell: XlsxCellModel | undefined,
  opts: { isPercent?: boolean } = {},
): {
  value: number | undefined;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  hadCentsSign?: boolean;
  hasInlineSuffix?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) return { value: eff };
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^[-–—\u2212]+$/.test(s) || /^(?:n\/?a|nm|n\/?m|nil|none)$/i.test(s)) return { value: undefined };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    const hadCentsSign = /¢|\bcents?\b/i.test(s);
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%¢]/g, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\/\s*(?:day|teu|ffe|rtm|shipment|cwt|pkg|package|mt|ton)\b/gi, "")
      .replace(/(?:\s|(?<=\d))(?:days?|d|teus?|ffes?|rtms?|cwt|cents?|x)\b/gi, "")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/^[\u2212\u2013]/, "-").replace(/,/g, "").trim();
    let mult = 1;
    let hasInlineSuffix = false;
    const sufM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*([BMK])$/i);
    if (sufM) {
      s = sufM[1]!;
      const u = sufM[2]!.toUpperCase();
      mult = u === "B" ? 1e9 : u === "M" ? 1e6 : 1e3;
      hasInlineSuffix = true;
    }
    if (!/^[+-]?\d+(?:\.\d+)?$/.test(s)) return { value: undefined };
    let v = Number(s) * mult;
    if (!Number.isFinite(v)) return { value: undefined };
    if (neg) v = -Math.abs(v);
    if (hadPercentSign && opts.isPercent) v = v / 100;
    return { value: v, explicitCcy, hadPercentSign, hadCentsSign, hasInlineSuffix };
  }
  return { value: undefined };
}

function normalizeRateValue(
  raw: number,
  cell: XlsxCellModel | undefined,
  hadPercentSign?: boolean,
  minDecimal = -1,
  maxDecimal = 2,
  colUsesWholePct = false,
  colHasDecimalVotes = false,
  sheetHasWholePctEvidence = false,
): number {
  if (hadPercentSign) return raw;
  if (cellHasRealPercentFmt(cell)) return raw;
  const maxWholePct = Math.max(100, Math.max(Math.abs(minDecimal), Math.abs(maxDecimal)) * 100);
  if (!colUsesWholePct && Math.abs(raw) > 1.0 && raw >= minDecimal && raw <= maxDecimal) {
    if ((maxDecimal > 1.0 && raw > 1.0) || (minDecimal < -1.0 && raw < -1.0)) {
      if (colHasDecimalVotes || !sheetHasWholePctEvidence) return raw;
    }
  }
  if (Math.abs(raw) > 1.0 && Math.abs(raw) <= maxWholePct) return raw / 100;
  if (colUsesWholePct && Math.abs(raw) > 0 && Math.abs(raw) <= 1.0) return raw / 100;
  return raw;
}

function isPeriodHeaderCell(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 60) return false;
  if (/^(?:FY\s*)?(?:19|20)\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^FY\s*['’]?\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^(?:Q[1-4]|[1-4]Q)\s*(?:FY\s*)?['’]?(?:19|20)?\d{2}(?:\s*(?:YTD|[AEPF]))?$/i.test(t)) return true;
  if (/^(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q[1-4]|[1-4]Q|H[12]|[12]H|YTD(?:\s*Q[1-4])?)$/i.test(t)) return true;
  if (/^(?:H[12]|[12]H|3M|6M|9M|12M|LTM|TTM)\s*(?:FY\s*)?['’]?(?:19|20)?\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^(?:Three|Six|Nine|Twelve)\s+Months?\s+Ended\b/i.test(t)) return true;
  if (/^(?:Year|Quarter)\s+Ended\b/i.test(t)) return true;
  return false;
}

function periodSortKey(period: string, idx: number): number {
  const yrM = period.match(/(?:19|20)\d{2}/);
  let yr = yrM ? Number(yrM[0]) : 0;
  if (!yr) {
    const shortM = period.match(/(?:FY|Q[1-4]|[1-4]Q|H[12]|[12]H|3M|6M|9M|LTM|TTM)\s*(?:FY\s*)?['’]?(\d{2})(?!\d)/i);
    if (shortM) yr = 2000 + Number(shortM[1]);
  }
  let sub = 12;
  if (/(?:(?:^|[^0-9A-Za-z])(?:Q1|1Q)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q1|1Q)\b|\b3M(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|\bMarch\b)/i.test(period)) {
    sub = 3;
  } else if (/(?:(?:^|[^0-9A-Za-z])(?:Q2|2Q|H1|1H)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q2|2Q|H1|1H)\b|\b6M(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|\bJune\b)/i.test(period)) {
    sub = 6;
  } else if (/(?:(?:^|[^0-9A-Za-z])(?:Q3|3Q|9M)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q3|3Q)\b|\bSeptember\b)/i.test(period)) {
    sub = 9;
  } else if (/(?:(?:^|[^0-9A-Za-z])(?:Q4|4Q)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q4|4Q)\b)/i.test(period)) {
    sub = 11.2;
  } else if (/(?:(?:^|[^0-9A-Za-z])(?:H2|2H)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:H2|2H)\b)/i.test(period)) {
    sub = 11.5;
  } else if (/\b(?:LTM|TTM)\b/i.test(period)) {
    sub = 12.2;
  }
  return yr * 100 + sub + idx * 0.001;
}

type LogKey =
  | "OWNERSHIP_DAYS"
  | "DRYDOCK_DAYS"
  | "AVAILABLE_DAYS"
  | "OPERATING_DAYS"
  | "FLEET_UTIL"
  | "VOYAGE_REV"
  | "VOYAGE_EXP"
  | "TCE_RATE"
  | "VESSEL_OPEX"
  | "VESSEL_OPEX_DAY"
  | "TEU_VOLUME"
  | "FREIGHT_RATE_TEU"
  | "CONTAINER_REV"
  | "BUNKER_EXP"
  | "BUNKER_SHARE"
  | "RAIL_RTM"
  | "RAIL_YIELD_RTM"
  | "LTL_SHIPMENTS"
  | "LTL_REV_SHIPMENT"
  | "LTL_CWT"
  | "LTL_REV_CWT"
  | "PARCEL_VOLUME"
  | "PARCEL_REV_PKG"
  | "FREIGHT_REV"
  | "OPERATING_EXP"
  | "OPERATING_RATIO"
  | "OP_MARGIN"
  | "EBITDA"
  | "EBITDA_MARGIN";

interface ClassifiedLogRow {
  key: LogKey;
  priority: number;
  isCentsUnit?: boolean;
  unitDivisor?: number;
  containerUnit?: "TEU" | "FFE";
  tonToCwtMult?: number;
  isGenericOr?: boolean;
  isGenericParcel?: boolean;
}

function classifyLogisticsRow(labelRaw: string): ClassifiedLogRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;
  const lClean = l
    .replace(
      /\(\s*(?:(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩¢]|USD|EUR|GBP|CHF|DKK|SEK|NOK|JPY|KRW|CNY|RMB|CAD|AUD|INR)\s*(?:in\s+(?:billions?|millions?|thousands?|actual)|[BMK])?(?:\s*\/\s*[A-Za-z0-9_,-]+)?|in\s+(?:billions?|millions?|thousands?|actual)|'?000s?|actual|exact|unscaled|%|x|days?|teus?|ffes?|rtms?|cwt|cents?(?:\s*\/\s*rtm)?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  if (/\b(?:guidance|consensus|budget|forecast\s+range|benchmark|target\s+range|note\s+\d|yoy\s+change|bps|basis\s+points?|variance|delta\s+vs)\b/i.test(l)) {
    return null;
  }

  const isTotal = /\b(?:total|consolidated|combined|fleet-?wide|network-?wide)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|normalized|pro[- ]forma)\b/i.test(l);
  const prio = isAdjusted ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*${CCY_TOK}|\\bin\\s+(?:millions?|billions?|thousands?)\\b`, "i").test(l);
  const hasPctMarker = /\(\s*%\s*\)|%/.test(l);
  const detectedContainerUnit: "TEU" | "FFE" | undefined = /\bffe\b|40[- ]?ft/i.test(l)
    ? "FFE"
    : /\bteu\b|20[- ]?ft/i.test(l)
      ? "TEU"
      : undefined;

  // 1. Maritime Fleet Days & Utilization
  if (/\b(?:(?:total\s+)?(?:vessel\s+)?ownership\s+days|calendar\s+vessel\s+days|owned\s+fleet\s+days)\b/i.test(lClean)) {
    return { key: "OWNERSHIP_DAYS", priority: prio };
  }
  if (/\b(?:dry[- ]?dock(?:ing)?\s+(?:and\s+off[- ]?hire\s+)?days|off[- ]?hire\s+(?:and\s+dry[- ]?dock\s+)?days|scheduled\s+dry[- ]?dock\s+days)\b/i.test(lClean) && !hasPctMarker) {
    return { key: "DRYDOCK_DAYS", priority: prio };
  }
  if (/\b(?:available\s+(?:vessel\s+|fleet\s+|revenue\s+)?days|net\s+available\s+days)\b/i.test(lClean)) {
    return { key: "AVAILABLE_DAYS", priority: prio };
  }
  if (/\b(?:operating\s+(?:vessel\s+|fleet\s+)?days|voyage\s+days|revenue\s+earning\s+days)\b/i.test(lClean)) {
    return { key: "OPERATING_DAYS", priority: prio };
  }
  if (/\b(?:fleet\s+utilization(?:\s+rate)?|vessel\s+utilization(?:\s+rate)?|container\s+load\s+factor)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "FLEET_UTIL", priority: prio };
  }

  // 2. Ocean Shipping TCE, Vessel OPEX/Day, TEU/FFE & Bunker (RT63-08 & RT63-09)
  const hasPerDayCue = /\b(?:per\s+day|daily)\b|\/\s*day\b/i.test(l);
  if (/\b(?:time\s+charter\s+equivalent|tce\s+rate|daily\s+tce|tce\s+per\s+day)\b/i.test(lClean) && !/\brevenue\b/i.test(l) && (!/\btotal\b/i.test(l) || hasPerDayCue)) {
    return { key: "TCE_RATE", priority: prio };
  }
  if (
    /\b(?:voyage\s+expenses?|voyage\s+costs?|direct\s+voyage\s+costs?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:margin|per\s+day|bunker|fuel|port|canal|commission|brokerage)\b/i.test(l) &&
    (!/[-–—:]\s*(?!total\b)/i.test(l) || /\btotal\b/i.test(l))
  ) {
    return { key: "VOYAGE_EXP", priority: prio };
  }
  if (/\b(?:voyage\s+revenues?|charter\s+revenues?|shipping\s+voyage\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|per\s+day|expenses?|bunker|fuel)\b/i.test(l)) {
    return { key: "VOYAGE_REV", priority: prio };
  }
  if (/\b(?:vessel\s+opex\s+per\s+day|daily\s+vessel\s+opex|vessel\s+operating\s+(?:expense|cost)\s+per\s+day|opex\s+per\s+vessel\s+day)\b/i.test(lClean)) {
    return { key: "VESSEL_OPEX_DAY", priority: prio };
  }
  if (/\b(?:vessel\s+operating\s+expenses?|vessel\s+opex|fleet\s+operating\s+expenses?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:per\s+day|daily|\/day)\b/i.test(l)) {
    return { key: "VESSEL_OPEX", priority: prio };
  }
  if (
    /\b(?:(?:average\s+)?(?:container\s+)?freight\s+rate\s+per\s+(?:teu|ffe)|revenue\s+per\s+(?:teu|ffe|40[- ]?ft\s+container|20[- ]?ft\s+container|container)|average\s+freight\s+rate)\b/i.test(l) ||
    (/\bfreight\s+rate\b/i.test(l) && /\/\s*(?:teu|ffe)\b/i.test(l))
  ) {
    return { key: "FREIGHT_RATE_TEU", priority: prio, containerUnit: detectedContainerUnit ?? "TEU" };
  }
  if (
    (/\b(?:(?:loaded\s+|container\s+|total\s+)?(?:teu|ffe)\s+volume|containers?\s+(?:carried|shipped|loaded)|volume\s+loaded\s+(?:teu|ffe))\b/i.test(l) ||
      (/\bcontainer\s+volume\b/i.test(l) && /\b(?:teu|ffe)\b/i.test(l))) &&
    !hasPctMarker &&
    !/\b(?:rate|revenue|per\s+teu|per\s+ffe)\b/i.test(l)
  ) {
    return { key: "TEU_VOLUME", priority: prio, containerUnit: detectedContainerUnit ?? "TEU" };
  }
  if (/\b(?:container\s+freight\s+revenues?|ocean\s+freight\s+revenues?|liner\s+freight\s+revenues?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:rate|per\s+teu|per\s+ffe|bunker|fuel)\b/i.test(l)) {
    return { key: "CONTAINER_REV", priority: prio };
  }
  if (
    (/\b(?:bunker\s+(?:fuel\s+)?(?:%|share\b|pct\b|as\s+%\s+of\b)|fuel\s+%\s+of\s+(?:voyage|freight|container)\s+revenue\b)/i.test(lClean) ||
      (hasPctMarker && /\bbunker\b/i.test(lClean))) &&
    !hasMoneyMarker
  ) {
    return { key: "BUNKER_SHARE", priority: prio };
  }
  if (/\b(?:bunker\s+(?:fuel\s+)?(?:expenses?|costs?)|marine\s+fuel\s+(?:expenses?|costs?))\b/i.test(lClean) && !hasPctMarker && !/\b(?:share|per\s+mt|per\s+ton)\b/i.test(l)) {
    return { key: "BUNKER_EXP", priority: prio };
  }

  // 3. Class I Rail, LTL Trucking & Parcel Express Unit Economics (RT63-01, RT63-07, RT63-18)
  if (/\b(?:revenue\s+per\s+(?:1,?000\s+|thousand\s+)?rtm|rail\s+yield(?:\s+per\s+(?:1,?000\s+|thousand\s+)?rtm)?|freight\s+yield\s+per\s+(?:1,?000\s+|thousand\s+)?(?:rtm|ton[- ]?mile)|cents?\s+per\s+(?:rtm|ton[- ]?mile))\b/i.test(lClean)) {
    const unitDivisor = /(?:\/|\bper\s+)(?:1,?000,?000|million)\s*(?:rtm|ton[- ]?mile)/i.test(l)
      ? 1e6
      : /(?:\/|\bper\s+)(?:1,?000|thousand)\s*(?:rtm|ton[- ]?mile)/i.test(l)
        ? 1e3
        : 1;
    return { key: "RAIL_YIELD_RTM", priority: prio, isCentsUnit: /¢|\bcents?\b/i.test(l), unitDivisor };
  }
  if (/\b(?:revenue\s+ton[- ]?miles?|\brtms?\b|rail\s+rtms?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:yield|revenue\s+per|per\s+(?:1,?000\s+|thousand\s+)?rtm|cents?)\b/i.test(l)) {
    return { key: "RAIL_RTM", priority: prio };
  }
  if (/\b(?:(?:ltl\s+)?revenue\s+per\s+shipment|yield\s+per\s+shipment)\b/i.test(lClean)) {
    return { key: "LTL_REV_SHIPMENT", priority: prio };
  }
  if (/\b(?:ltl\s+shipments?|total\s+ltl\s+shipments?|freight\s+shipments?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:revenue|per\s+shipment|weight)\b/i.test(l)) {
    return { key: "LTL_SHIPMENTS", priority: prio };
  }
  if (/\b(?:(?:ltl\s+)?revenue\s+per\s+(?:cwt|hundredweight)|yield\s+per\s+(?:cwt|hundredweight))\b/i.test(lClean)) {
    return { key: "LTL_REV_CWT", priority: prio };
  }
  if (/\b(?:(?:ltl\s+)?(?:total\s+)?(?:weight|tonnage)\s+(?:in\s+)?cwt|total\s+cwt|hundredweight\s+volume)\b/i.test(lClean) && !hasPctMarker && !/\b(?:revenue\s+per|per\s+cwt|yield)\b/i.test(l)) {
    return { key: "LTL_CWT", priority: prio, tonToCwtMult: 1 };
  }
  if (/\b(?:(?:ltl\s+|freight\s+)?total\s+tonnage|ltl\s+tonnage)\b/i.test(lClean) && /\btons?\b/i.test(l) && !hasPctMarker && !/\b(?:cwt|per\s+ton|revenue)\b/i.test(l)) {
    // RT63-18: 1 short ton = 20 CWT (hundredweight)!
    return { key: "LTL_CWT", priority: Math.max(1, prio - 1), tonToCwtMult: 20 };
  }
  if (/\b(?:(?:parcel\s+)?revenue\s+per\s+(?:package|piece|parcel)|yield\s+per\s+(?:package|parcel))\b/i.test(lClean)) {
    return { key: "PARCEL_REV_PKG", priority: prio };
  }
  if (
    /\b(?:(?:total\s+)?(?:parcel|package)\s+volume|packages?\s+delivered|total\s+packages?)\b/i.test(lClean) &&
    !hasPctMarker &&
    !/\b(?:revenue|per\s+package|yield|average\s+daily|daily|\badv\b)\b/i.test(l)
  ) {
    const isGenericParcel = !/\b(?:parcel|freight|express|courier|carrier)\b/i.test(l);
    return { key: "PARCEL_VOLUME", priority: prio, isGenericParcel };
  }

  // 4. Operating Ratio, Operating Margin & EBITDA Margin
  if (/\b(?:(?:rail(?:road)?|ltl|freight|consolidated|total|parcel)?\s*operating\s+ratio)\b/i.test(lClean) && !hasMoneyMarker) {
    const isGenericOr = !/\b(?:rail(?:road)?|ltl|freight|parcel|trucking|shipping|logistics|carrier)\b/i.test(l);
    return { key: "OPERATING_RATIO", priority: prio, isGenericOr };
  }
  if (/\b(?:(?:freight|rail(?:road)?|ltl|shipping|logistics|consolidated|total)?\s*operating\s+margin)\b/i.test(lClean) && !/\b(?:ebitda|gross)\b/i.test(l) && !hasMoneyMarker) {
    return { key: "OP_MARGIN", priority: prio };
  }
  if (/\b(?:(?:freight|shipping|logistics|consolidated|total)?\s*ebitda\s+margin)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "EBITDA_MARGIN", priority: prio };
  }
  if (/\b(?:(?:freight|shipping|logistics|consolidated|total)?\s*ebitda)\b/i.test(lClean) && !hasPctMarker && !/\b(?:margin|ratio)\b/i.test(l)) {
    return { key: "EBITDA", priority: prio };
  }
  if (/\b(?:(?:total|consolidated|rail(?:road)?|ltl|freight|parcel)\s+operating\s+expenses?|operating\s+expenses?)\b/i.test(lClean) && !hasPctMarker && !/\b(?:vessel|fleet|voyage|ratio|margin|per\s+day)\b/i.test(l)) {
    return { key: "OPERATING_EXP", priority: prio };
  }
  if (
    (/\b(?:(?:total|consolidated|rail(?:road)?|ltl|freight|parcel|logistics|shipping)\s+revenues?|total\s+freight\s+revenues?)\b/i.test(lClean) ||
      /^revenues?$/i.test(lClean)) &&
    !hasPctMarker &&
    !/\b(?:margin|ratio|per\s+|yield|voyage|container|ocean|liner|ton[- ]?miles?|bunker|fuel)\b/i.test(l)
  ) {
    const revPrio = /^revenues?$/i.test(lClean) ? 1 : prio;
    return { key: "FREIGHT_REV", priority: revPrio };
  }

  return null;
}

const STRONG_LOGISTICS_ANCHOR_KEYS = new Set<LogKey>([
  "OWNERSHIP_DAYS",
  "DRYDOCK_DAYS",
  "AVAILABLE_DAYS",
  "TCE_RATE",
  "VOYAGE_REV",
  "VOYAGE_EXP",
  "VESSEL_OPEX",
  "VESSEL_OPEX_DAY",
  "TEU_VOLUME",
  "FREIGHT_RATE_TEU",
  "CONTAINER_REV",
  "BUNKER_EXP",
  "BUNKER_SHARE",
  "RAIL_RTM",
  "RAIL_YIELD_RTM",
  "LTL_SHIPMENTS",
  "LTL_REV_SHIPMENT",
  "LTL_CWT",
  "LTL_REV_CWT",
  "PARCEL_VOLUME",
  "PARCEL_REV_PKG",
  "OPERATING_RATIO",
]);

function dedupRefs(refs: LogisticsCellRef[]): LogisticsCellRef[] {
  const seen = new Set<string>();
  const out: LogisticsCellRef[] = [];
  for (const r of refs) {
    const k = `${r.sheet}!${r.address}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(r);
    }
  }
  return out;
}

export function runShippingLogisticsAudit(
  input: { pdfModel?: PdfExtractionResult; xlsxModel?: XlsxWorkbookModel },
  options?: LogisticsAuditOptions,
): LogisticsAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: LogisticsAuditCheck[] = [];
  const schedule: LogisticsPeriodSchedule[] = [];

  const emptyMetrics: LogisticsAuditMetrics = {
    standardLabel: "Maritime Shipping, Freight Logistics & Class I Rail Economics",
    periodCount: 0,
  };

  if (!wb || wb.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency: options?.currency?.toUpperCase() ?? "USD",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  let checkIdx = 1;
  const nextId = () => `LOG-${checkIdx++}`;
  const detectedCurrencies = new Set<string>();
  let hasMaritimeSignals = false;
  let hasRailLtlSignals = false;

  for (const sheet of wb.sheets) {
    const byRow = new Map<number, XlsxCellModel[]>();
    let maxRow = 0;
    for (const cell of sheet.cells.values()) {
      const r = cell.row;
      if (r > maxRow) maxRow = r;
      let arr = byRow.get(r);
      if (!arr) {
        arr = [];
        byRow.set(r, arr);
      }
      arr.push(cell);
    }

    let headerRowIdx = -1;
    let labelColIdx = 1;
    let periodCols: Array<{ colIdx: number; period: string }> = [];
    for (let r = 1; r <= Math.min(9, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      const found: Array<{ colIdx: number; period: string }> = [];
      for (const c of rowCells) {
        if (c.col <= 1) continue;
        const eff = cellEffectiveValue(c);
        const s =
          typeof eff === "string"
            ? eff.trim()
            : typeof eff === "number" && eff >= 1990 && eff <= 2099 && Number.isInteger(eff)
              ? `FY ${eff}`
              : "";
        if (s && isPeriodHeaderCell(s)) found.push({ colIdx: c.col, period: s });
      }
      if (found.length > periodCols.length) {
        found.sort((a, b) => a.colIdx - b.colIdx);
        headerRowIdx = r;
        periodCols = found;
        const firstPeriodCol = found[0]!.colIdx;
        const candidateLbl = rowCells.find((c) => c.col < firstPeriodCol && typeof cellEffectiveValue(c) === "string");
        labelColIdx = candidateLbl ? candidateLbl.col : 1;
      }
    }
    if (headerRowIdx < 1 || periodCols.length === 0) continue;

    // Header-only banner text (strictly rows 1..headerRowIdx)
    const bannerParts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(headerRowIdx, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      for (const c of rowCells) {
        const eff = cellEffectiveValue(c);
        if (typeof eff === "string" && eff.trim()) bannerParts.push(eff.trim());
      }
    }
    const bannerText = bannerParts.join(" | ");

    const isNonLogBanner =
      /\b(?:reit|nareit|epra|same-?store\s+noi|basel\s+iii|cet1|airline|air\s+lines?|air\s+cargo|aviation|rasm|casm|telecom|arpu|revpar|usali|gmv|same-?store\s+sales|proved\s+reserves|smog|ferc|asc\s*980|rate\s+base|asc\s+944|ifrs\s+17|pharma(?:ceutical)?|biotech|rnpv|gross[- ]to[- ]net|semiconductor|foundry|wafer|\bpue\b|ai\s+data\s+center|automotive|electric\s+vehicle|gigafactory|zev\s+credits?|defense|aerospace|funded\s+backlog|saas|software\s+as\s+a\s+service|e[- ]?commerce|marketplace|retail|store|cloud)\b/i.test(
        bannerText,
      );
    const hasLogBannerAnchor =
      /\b(?:maritime|shipping|container\s+line|tanker|dry\s+bulk|freight|logistics|railroad|rail\s+network|class\s+i\s+rail|trucking|\bltl\b|parcel|supply\s+chain|maersk|hapag[- ]lloyd|\bzim\b|frontline|star\s+bulk|union\s+pacific|\bcsx\b|norfolk\s+southern|old\s+dominion|\bodfl\b|\bxpo\b|\bups\b|fedex|\bdhl\b|\bteu\b|\bffe\b|\btce\b|bunker)\b/i.test(
        bannerText,
      );

    const sheetCcy = options?.currency?.toUpperCase() ?? inferCurrencyFromText(bannerText) ?? "USD";
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetVolScale = inferVolumeScaleFromText(bannerText, { sectionMode: true }) ?? 1;

    interface MappedRow {
      rowIdx: number;
      label: string;
      key: LogKey;
      priority: number;
      isCentsUnit?: boolean;
      unitDivisor?: number;
      containerUnit?: "TEU" | "FFE";
      tonToCwtMult?: number;
      isGenericOr?: boolean;
      isGenericParcel?: boolean;
      sectionMoneyScale?: number;
      sectionVolScale?: number;
    }

    const mappedRows: MappedRow[] = [];
    const distinctKeys = new Set<LogKey>();
    const strongAnchorsFound = new Set<LogKey>();
    let activeSectionMoneyScale: number | undefined;
    let activeSectionVolScale: number | undefined;

    for (let r = headerRowIdx + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) continue;
      const labelCell =
        rowCells.find((c) => c.col === labelColIdx) ??
        rowCells.find((c) => c.col < periodCols[0]!.colIdx) ??
        rowCells[0];
      const lblVal = cellEffectiveValue(labelCell);
      const label = typeof lblVal === "string" ? lblVal.trim() : "";
      if (!label) continue;

      const hasNumericData = periodCols.some((pc) => {
        const c = rowCells.find((rc) => rc.col === pc.colIdx);
        if (!c) return false;
        if (cellErrorCode(c) !== null || c.formula !== undefined) return true;
        const ev = cellEffectiveValue(c);
        return ev !== undefined && ev !== null && ev !== "";
      });

      if (!hasNumericData) {
        const sv = inferVolumeScaleFromText(label, { sectionMode: true });
        const sm = inferMoneyScaleFromText(label);
        activeSectionVolScale = sv;
        // RT63-11: Only reset activeSectionMoneyScale when explicit new money scale OR explicit volume-only section header!
        if (sm !== undefined) activeSectionMoneyScale = sm;
        else if (sv !== undefined) activeSectionMoneyScale = undefined;
        continue;
      }

      const cls = classifyLogisticsRow(label);
      if (!cls) continue;
      distinctKeys.add(cls.key);
      const isStrongAnchor =
        STRONG_LOGISTICS_ANCHOR_KEYS.has(cls.key) &&
        !(cls.isGenericOr && !hasLogBannerAnchor) &&
        !(cls.isGenericParcel && !hasLogBannerAnchor);
      if (isStrongAnchor) strongAnchorsFound.add(cls.key);
      mappedRows.push({
        rowIdx: r,
        label,
        key: cls.key,
        priority: cls.priority,
        isCentsUnit: cls.isCentsUnit,
        unitDivisor: cls.unitDivisor,
        containerUnit: cls.containerUnit,
        tonToCwtMult: cls.tonToCwtMult,
        isGenericOr: cls.isGenericOr,
        isGenericParcel: cls.isGenericParcel,
        sectionMoneyScale: activeSectionMoneyScale,
        sectionVolScale: activeSectionVolScale,
      });
    }

    if (distinctKeys.size < 2) continue;
    if (strongAnchorsFound.size === 0 && !hasLogBannerAnchor) continue;
    if (isNonLogBanner && !hasLogBannerAnchor) continue;

    detectedCurrencies.add(sheetCcy);

    const bestRowByKey = new Map<LogKey, MappedRow>();
    for (const mr of mappedRows) {
      const prev = bestRowByKey.get(mr.key);
      if (!prev || mr.priority > prev.priority) bestRowByKey.set(mr.key, mr);
    }

    const RATE_KEYS = new Set<LogKey>([
      "FLEET_UTIL",
      "BUNKER_SHARE",
      "OPERATING_RATIO",
      "OP_MARGIN",
      "EBITDA_MARGIN",
    ]);

    const chronoPeriodCols = [...periodCols].sort((a, b) => periodSortKey(a.period, a.colIdx) - periodSortKey(b.period, b.colIdx));

    let sheetWholePctVotes = 0;
    let sheetDecimalPctVotes = 0;
    for (const pcProbe of chronoPeriodCols) {
      for (const rk of RATE_KEYS) {
        const mr = bestRowByKey.get(rk);
        if (!mr) continue;
        const c = (byRow.get(mr.rowIdx) ?? []).find((x) => x.col === pcProbe.colIdx);
        if (!c || cellHasRealPercentFmt(c)) continue;
        const ev = cellEffectiveValue(c);
        if (typeof ev === "number" && Number.isFinite(ev) && ev !== 0) {
          if (Math.abs(ev) > 5 && Math.abs(ev) <= 250) sheetWholePctVotes++;
          else if (Math.abs(ev) > 0 && Math.abs(ev) < 1) sheetDecimalPctVotes++;
        }
      }
    }

    for (const pc of chronoPeriodCols) {
      const period = pc.period;

      let wholePctVotes = 0;
      let decimalPctVotes = 0;
      for (const rk of RATE_KEYS) {
        const mr = bestRowByKey.get(rk);
        if (!mr) continue;
        const c = (byRow.get(mr.rowIdx) ?? []).find((x) => x.col === pc.colIdx);
        if (!c || cellHasRealPercentFmt(c)) continue;
        const ev = cellEffectiveValue(c);
        if (typeof ev === "number" && Number.isFinite(ev) && ev !== 0) {
          if (Math.abs(ev) > 5 && Math.abs(ev) <= 250) wholePctVotes++;
          else if (Math.abs(ev) > 0 && Math.abs(ev) < 1) decimalPctVotes++;
        }
      }
      const colUsesWholePct =
        wholePctVotes > 0 || decimalPctVotes > 0
          ? wholePctVotes > decimalPctVotes
          : sheetWholePctVotes > sheetDecimalPctVotes;

      interface ReadSlot {
        value?: number;
        ref?: LogisticsCellRef;
        err?: string;
        crossCcy?: string;
        localScale: number;
      }

      const slots = new Map<LogKey, ReadSlot>();

      const readKey = (
        key: LogKey,
        kind: "MONEY" | "UNIT_RATE" | "RATE" | "VOLUME" | "DAYS",
        opts?: { allowNeg?: boolean; minVal?: number; maxVal?: number },
      ): ReadSlot => {
        const mr = bestRowByKey.get(key);
        if (!mr) return { localScale: sheetMoneyScale };
        const rowCells = byRow.get(mr.rowIdx) ?? [];
        const cell = rowCells.find((c) => c.col === pc.colIdx);
        if (!cell) return { localScale: sheetMoneyScale };
        const ref: LogisticsCellRef = { sheet: sheet.name, address: cell.address, label: mr.label };
        const err = cellErrorCode(cell);
        if (err) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: `${key}_ERR`,
            label: `${mr.label} Formula Error (${period})`,
            expected: "Valid Numeric Value",
            actual: err,
            variance: 0,
            unit: "TEXT",
            status: "FAIL",
            detail: `Cell ${sheet.name}!${cell.address} evaluates to Excel error ${err}; dependent Shipping/Logistics proofs halted.`,
            refs: [ref],
          });
          return { ref, err, localScale: sheetMoneyScale };
        }

        const parsed = parseNumericWithCurrency(cell, { isPercent: kind === "RATE" });
        if (parsed.explicitCcy && parsed.explicitCcy !== sheetCcy) {
          const msg = `${sheet.name}!${cell.address} (${period}) uses explicit currency ${parsed.explicitCcy} vs sheet currency ${sheetCcy}.`;
          if (!warnings.includes(msg)) warnings.push(msg);
        }
        if (parsed.value === undefined) return { ref, localScale: sheetMoneyScale };

        if (kind === "MONEY") {
          const rowScale = inferMoneyScaleFromText(mr.label);
          const localScale = rowScale ?? mr.sectionMoneyScale ?? sheetMoneyScale;
          const scaled = parsed.hasInlineSuffix ? parsed.value : parsed.value * localScale;
          if (opts?.allowNeg === false && scaled < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: scaled,
              variance: scaled,
              unit: "CURRENCY",
              status: "FAIL",
              detail: `${mr.label} (${formatLogisticsMoney(scaled, sheetCcy)}) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: scaled, ref, localScale };
        }

        if (kind === "UNIT_RATE") {
          const rowCcy = inferCurrencyFromText(mr.label);
          let crossCcy: string | undefined;
          if (rowCcy && rowCcy !== sheetCcy) {
            crossCcy = rowCcy;
            const msg = `${sheet.name}!${cell.address} (${mr.label}) specifies currency ${rowCcy} vs sheet currency ${sheetCcy}; cross-currency proof halted.`;
            if (!warnings.includes(msg)) warnings.push(msg);
          }
          const rowScale = inferMoneyScaleFromText(mr.label) ?? 1;
          let scaled = parsed.hasInlineSuffix ? parsed.value : parsed.value * rowScale;
          // RT63-01: Divide by per-1,000 / per-million denominator (e.g. $/1,000 RTM -> / 1e3)
          if (mr.unitDivisor && mr.unitDivisor !== 1) {
            scaled = scaled / mr.unitDivisor;
          }
          // RT63-06: Don't divide explicit "$0.06" by 100 even when row label says (cents/RTM); emit warning!
          if (key === "RAIL_YIELD_RTM") {
            if (mr.isCentsUnit && parsed.explicitCcy && !parsed.hadCentsSign) {
              const msg = `${sheet.name}!${cell.address} (${mr.label}) contains explicit currency ${parsed.explicitCcy} conflicting with cents/RTM row unit; treated as ${parsed.explicitCcy}/RTM.`;
              if (!warnings.includes(msg)) warnings.push(msg);
            } else if (parsed.hadCentsSign || (mr.isCentsUnit && !parsed.explicitCcy)) {
              scaled = scaled / 100;
            }
          }
          if (opts?.allowNeg === false && scaled < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: scaled,
              variance: scaled,
              unit: "RATE_UNIT",
              status: "FAIL",
              detail: `${mr.label} (${formatLogisticsMoney(scaled, sheetCcy)}) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale: rowScale };
          }
          return { value: scaled, ref, crossCcy, localScale: rowScale };
        }

        if (kind === "RATE") {
          const minV = opts?.minVal ?? -1;
          const maxV = opts?.maxVal ?? 2.0;
          const rate = normalizeRateValue(
            parsed.value,
            cell,
            parsed.hadPercentSign,
            minV,
            maxV,
            colUsesWholePct,
            decimalPctVotes > 0,
            sheetWholePctVotes > 0,
          );
          if (rate < minV || rate > maxV) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: `${fmtPct(minV)}..${fmtPct(maxV)}`,
              actual: rate,
              variance: rate,
              unit: "PERCENT",
              status: "FAIL",
              detail: `${mr.label} (${fmtPct(rate)}) falls outside valid range [${fmtPct(minV)}, ${fmtPct(maxV)}].`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_RANGE", localScale: 1 };
          }
          return { value: rate, ref, localScale: 1 };
        }

        if (kind === "VOLUME") {
          const rowScale = inferVolumeScaleFromText(mr.label);
          const localScale = rowScale ?? mr.sectionVolScale ?? sheetVolScale;
          let units = parsed.hasInlineSuffix ? parsed.value : parsed.value * localScale;
          if (key === "LTL_CWT" && mr.tonToCwtMult && mr.tonToCwtMult !== 1) {
            units = units * mr.tonToCwtMult;
          }
          if (units < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: units,
              variance: units,
              unit: "TEXT",
              status: "FAIL",
              detail: `${mr.label} cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: units, ref, localScale };
        }

        // DAYS
        const minV = opts?.minVal ?? 0;
        const maxV = opts?.maxVal ?? 1e8;
        if (parsed.value < minV || parsed.value > maxV) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: `${key}_ERR`,
            label: `${mr.label} Domain Violation (${period})`,
            expected: `${minV}..${maxV}`,
            actual: parsed.value,
            variance: parsed.value,
            unit: "DAYS",
            status: "FAIL",
            detail: `${mr.label} (${parsed.value}) falls outside valid range [${minV}, ${maxV}].`,
            refs: [ref],
          });
          return { ref, err: "DOMAIN_RANGE", localScale: 1 };
        }
        return { value: parsed.value, ref, localScale: 1 };
      };

      slots.set("OWNERSHIP_DAYS", readKey("OWNERSHIP_DAYS", "DAYS"));
      slots.set("DRYDOCK_DAYS", readKey("DRYDOCK_DAYS", "DAYS"));
      slots.set("AVAILABLE_DAYS", readKey("AVAILABLE_DAYS", "DAYS"));
      slots.set("OPERATING_DAYS", readKey("OPERATING_DAYS", "DAYS"));
      slots.set("FLEET_UTIL", readKey("FLEET_UTIL", "RATE", { minVal: 0, maxVal: 1.05 }));
      slots.set("VOYAGE_REV", readKey("VOYAGE_REV", "MONEY", { allowNeg: false }));
      slots.set("VOYAGE_EXP", readKey("VOYAGE_EXP", "MONEY", { allowNeg: true }));
      slots.set("TCE_RATE", readKey("TCE_RATE", "UNIT_RATE", { allowNeg: true }));
      slots.set("VESSEL_OPEX", readKey("VESSEL_OPEX", "MONEY", { allowNeg: true }));
      slots.set("VESSEL_OPEX_DAY", readKey("VESSEL_OPEX_DAY", "UNIT_RATE", { allowNeg: false }));
      slots.set("TEU_VOLUME", readKey("TEU_VOLUME", "VOLUME"));
      slots.set("FREIGHT_RATE_TEU", readKey("FREIGHT_RATE_TEU", "UNIT_RATE", { allowNeg: false }));
      slots.set("CONTAINER_REV", readKey("CONTAINER_REV", "MONEY", { allowNeg: false }));
      slots.set("BUNKER_EXP", readKey("BUNKER_EXP", "MONEY", { allowNeg: true }));
      slots.set("BUNKER_SHARE", readKey("BUNKER_SHARE", "RATE", { minVal: 0, maxVal: 2.5 }));
      slots.set("RAIL_RTM", readKey("RAIL_RTM", "VOLUME"));
      slots.set("RAIL_YIELD_RTM", readKey("RAIL_YIELD_RTM", "UNIT_RATE", { allowNeg: false }));
      slots.set("LTL_SHIPMENTS", readKey("LTL_SHIPMENTS", "VOLUME"));
      slots.set("LTL_REV_SHIPMENT", readKey("LTL_REV_SHIPMENT", "UNIT_RATE", { allowNeg: false }));
      slots.set("LTL_CWT", readKey("LTL_CWT", "VOLUME"));
      slots.set("LTL_REV_CWT", readKey("LTL_REV_CWT", "UNIT_RATE", { allowNeg: false }));
      slots.set("PARCEL_VOLUME", readKey("PARCEL_VOLUME", "VOLUME"));
      slots.set("PARCEL_REV_PKG", readKey("PARCEL_REV_PKG", "UNIT_RATE", { allowNeg: false }));
      slots.set("FREIGHT_REV", readKey("FREIGHT_REV", "MONEY", { allowNeg: false }));
      slots.set("OPERATING_EXP", readKey("OPERATING_EXP", "MONEY", { allowNeg: true }));
      slots.set("OPERATING_RATIO", readKey("OPERATING_RATIO", "RATE", { minVal: 0, maxVal: 2.5 }));
      slots.set("OP_MARGIN", readKey("OP_MARGIN", "RATE", { minVal: -1.5, maxVal: 1.0 }));
      slots.set("EBITDA", readKey("EBITDA", "MONEY", { allowNeg: true }));
      slots.set("EBITDA_MARGIN", readKey("EBITDA_MARGIN", "RATE", { minVal: -1.5, maxVal: 1.0 }));

      const get = (k: LogKey) => slots.get(k)!;
      const isZeroDecCcy = sheetCcy === "JPY" || sheetCcy === "KRW";
      const moneyTol = (base: number, localScale: number): number => {
        if (options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0) {
          return Math.max(options.materiality, 1e-6 * Math.max(1, Math.abs(base)));
        }
        return Math.max(0.015 * localScale, 0.005 * Math.abs(base));
      };
      const pctTol = (expected: number): number => Math.max(0.0025, 0.005 * Math.abs(expected));
      const rateDayTol = (expected: number): number => {
        if (options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0) {
          return Math.max(options.materiality, 1e-6 * Math.max(1, Math.abs(expected)));
        }
        return Math.max(isZeroDecCcy ? 500 : 10, 0.01 * Math.abs(expected));
      };

      const ownDays = get("OWNERSHIP_DAYS");
      const dryDays = get("DRYDOCK_DAYS");
      const availDays = get("AVAILABLE_DAYS");
      const opDays = get("OPERATING_DAYS");
      const fleetUtil = get("FLEET_UTIL");
      const voyRev = get("VOYAGE_REV");
      const voyExp = get("VOYAGE_EXP");
      const tce = get("TCE_RATE");
      const vOpex = get("VESSEL_OPEX");
      const vOpexDay = get("VESSEL_OPEX_DAY");
      const teu = get("TEU_VOLUME");
      const rateTeu = get("FREIGHT_RATE_TEU");
      const contRev = get("CONTAINER_REV");
      const bunker = get("BUNKER_EXP");
      const bunkerShare = get("BUNKER_SHARE");
      const rtm = get("RAIL_RTM");
      const yieldRtm = get("RAIL_YIELD_RTM");
      const ltlShip = get("LTL_SHIPMENTS");
      const ltlRevShip = get("LTL_REV_SHIPMENT");
      const ltlCwt = get("LTL_CWT");
      const ltlRevCwt = get("LTL_REV_CWT");
      const pkgVol = get("PARCEL_VOLUME");
      const pkgRev = get("PARCEL_REV_PKG");
      const frtRev = get("FREIGHT_REV");
      const opExp = get("OPERATING_EXP");
      const opRatio = get("OPERATING_RATIO");
      const opMargin = get("OP_MARGIN");
      const ebitda = get("EBITDA");
      const ebitdaMargin = get("EBITDA_MARGIN");

      // Cross-row domain checks for maritime days
      const dryExceedsOwn = Boolean(
        dryDays.value !== undefined && ownDays.value !== undefined && ownDays.value > 0 && !dryDays.err && !ownDays.err && dryDays.value > ownDays.value * 1.005,
      );
      if (dryExceedsOwn) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DRYDOCK_DAYS_ERR",
          label: `Drydock / Off-Hire Days Exceed Ownership Days (${period})`,
          expected: `<= ${ownDays.value!.toLocaleString("en-US")} days`,
          actual: dryDays.value!,
          variance: dryDays.value! - ownDays.value!,
          unit: "DAYS",
          status: "FAIL",
          detail: `Drydock / Off-Hire Days (${dryDays.value!.toLocaleString("en-US")}) exceed Ownership Days (${ownDays.value!.toLocaleString("en-US")}).`,
          refs: dedupRefs([dryDays.ref!, ownDays.ref!]),
        });
      }

      // 1. Vessel Available Days Bridge: Ownership Days - Drydock Days = Available Days
      if (!dryExceedsOwn && ownDays.value !== undefined && dryDays.value !== undefined && availDays.value !== undefined && !ownDays.err && !dryDays.err && !availDays.err) {
        hasMaritimeSignals = true;
        const expAvail = ownDays.value - dryDays.value;
        const variance = availDays.value - expAvail;
        const tol = Math.max(1, 0.005 * Math.max(1, Math.abs(expAvail)));
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_AVAIL_DAYS_PROOF",
          label: `Vessel Available Days Bridge (${period})`,
          expected: expAvail,
          actual: availDays.value,
          variance,
          unit: "DAYS",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Ownership Days (${ownDays.value.toLocaleString("en-US")}) − Drydock/Off-Hire (${dryDays.value.toLocaleString("en-US")}) = ${expAvail.toLocaleString("en-US")} vs Available Days ${availDays.value.toLocaleString("en-US")}.`,
          refs: dedupRefs([ownDays.ref!, dryDays.ref!, availDays.ref!]),
        });
      }

      // 2. Fleet Utilization Proof: Operating Days / Available Days (RT63-04: cross-row Operating > Available / Ownership domain check!)
      const effAvailDays =
        availDays.value !== undefined && !availDays.err
          ? availDays.value
          : ownDays.value !== undefined && dryDays.value !== undefined && !ownDays.err && !dryDays.err && !dryExceedsOwn
            ? ownDays.value - dryDays.value
            : undefined;
      const opExceedsCap = Boolean(
        opDays.value !== undefined &&
          !opDays.err &&
          ((effAvailDays !== undefined && effAvailDays > 0 && opDays.value > effAvailDays * 1.005) ||
            (ownDays.value !== undefined && ownDays.value > 0 && !ownDays.err && opDays.value > ownDays.value * 1.005)),
      );
      if (opExceedsCap) {
        const capVal = effAvailDays !== undefined ? effAvailDays : ownDays.value!;
        const capLbl = effAvailDays !== undefined ? "Available Days" : "Ownership Days";
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "OPERATING_DAYS_ERR",
          label: `Operating Days Exceed ${capLbl} (${period})`,
          expected: `<= ${capVal.toLocaleString("en-US")} days`,
          actual: opDays.value!,
          variance: opDays.value! - capVal,
          unit: "DAYS",
          status: "FAIL",
          detail: `Operating Days (${opDays.value!.toLocaleString("en-US")}) exceed ${capLbl} (${capVal.toLocaleString("en-US")}).`,
          refs: dedupRefs([opDays.ref!, availDays.ref, ownDays.ref].filter((r): r is LogisticsCellRef => Boolean(r))),
        });
      }
      let fleetUtilFailed = false;
      if (!opExceedsCap && opDays.value !== undefined && effAvailDays !== undefined && effAvailDays > 0 && fleetUtil.value !== undefined && !opDays.err && !availDays.err && !fleetUtil.err) {
        hasMaritimeSignals = true;
        const expUtil = opDays.value / effAvailDays;
        const variance = fleetUtil.value - expUtil;
        const tol = pctTol(expUtil);
        const passed = Math.abs(variance) <= tol;
        if (!passed) fleetUtilFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_FLEET_UTIL_PROOF",
          label: `Fleet Utilization Proof (${period})`,
          expected: expUtil,
          actual: fleetUtil.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Operating Days (${opDays.value.toLocaleString("en-US")}) / Available Days (${effAvailDays.toLocaleString("en-US")}) = ${fmtPct(expUtil)} vs reported ${fmtPct(fleetUtil.value)}.`,
          refs: dedupRefs([opDays.ref!, availDays.ref, ownDays.ref, dryDays.ref, fleetUtil.ref!].filter((r): r is LogisticsCellRef => Boolean(r))),
        });
      }

      // 3. Ocean Shipping Time Charter Equivalent (TCE) Proof (RT63-17: halt on cross-currency UNIT_RATE!)
      let tceFailed = false;
      if (voyRev.value !== undefined && voyExp.value !== undefined && opDays.value !== undefined && opDays.value > 0 && tce.value !== undefined && !voyRev.err && !voyExp.err && !opDays.err && !tce.err && !tce.crossCcy) {
        hasMaritimeSignals = true;
        const voyExpMag = Math.abs(voyExp.value);
        const expTce = (voyRev.value - voyExpMag) / opDays.value;
        const variance = tce.value - expTce;
        const tol = rateDayTol(expTce);
        const passed = Math.abs(variance) <= tol;
        if (!passed) tceFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_TCE_RATE_PROOF",
          label: `Time Charter Equivalent (TCE) Rate Proof (${period})`,
          expected: expTce,
          actual: tce.value,
          variance,
          unit: "RATE_DAY",
          status: passed ? "PASS" : "FAIL",
          detail: `(Voyage Rev ${formatLogisticsMoney(voyRev.value, sheetCcy)} − Voyage Exp ${formatLogisticsMoney(voyExpMag, sheetCcy)}) / Operating Days (${opDays.value.toLocaleString("en-US")}) = ${formatLogisticsMoney(expTce, sheetCcy)}/day vs reported ${formatLogisticsMoney(tce.value, sheetCcy)}/day.`,
          refs: dedupRefs([voyRev.ref!, voyExp.ref!, opDays.ref!, tce.ref!]),
        });
      }

      // 4. Daily Vessel OPEX Proof: |Vessel OPEX| / Ownership Days
      let vOpexDayFailed = false;
      if (vOpex.value !== undefined && ownDays.value !== undefined && ownDays.value > 0 && vOpexDay.value !== undefined && !vOpex.err && !ownDays.err && !vOpexDay.err && !vOpexDay.crossCcy) {
        hasMaritimeSignals = true;
        const opexMag = Math.abs(vOpex.value);
        const expOpexDay = opexMag / ownDays.value;
        const variance = vOpexDay.value - expOpexDay;
        const tol = rateDayTol(expOpexDay);
        const passed = Math.abs(variance) <= tol;
        if (!passed) vOpexDayFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_VESSEL_OPEX_DAY_PROOF",
          label: `Daily Vessel OPEX Proof (${period})`,
          expected: expOpexDay,
          actual: vOpexDay.value,
          variance,
          unit: "RATE_DAY",
          status: passed ? "PASS" : "FAIL",
          detail: `Vessel OPEX (${formatLogisticsMoney(opexMag, sheetCcy)}) / Ownership Days (${ownDays.value.toLocaleString("en-US")}) = ${formatLogisticsMoney(expOpexDay, sheetCcy)}/day vs reported ${formatLogisticsMoney(vOpexDay.value, sheetCcy)}/day.`,
          refs: dedupRefs([vOpex.ref!, ownDays.ref!, vOpexDay.ref!]),
        });
      }

      // 5. Container TEU/FFE Freight Revenue Proof (RT63-08: preserve FFE vs TEU!)
      const containerUnit: "TEU" | "FFE" =
        bestRowByKey.get("TEU_VOLUME")?.containerUnit ?? bestRowByKey.get("FREIGHT_RATE_TEU")?.containerUnit ?? "TEU";
      const effContRevSlot = contRev.value !== undefined ? contRev : frtRev;
      const effContRevBlocked = contRev.err !== undefined || (contRev.value === undefined && frtRev.err !== undefined);
      if (teu.value !== undefined && rateTeu.value !== undefined && effContRevSlot.value !== undefined && !teu.err && !rateTeu.err && !rateTeu.crossCcy && !effContRevBlocked) {
        hasMaritimeSignals = true;
        const expRev = teu.value * rateTeu.value;
        const variance = effContRevSlot.value - expRev;
        const tol = moneyTol(expRev, effContRevSlot.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_TEU_FREIGHT_REV_PROOF",
          label: `Container ${containerUnit} × Freight Rate Revenue Proof (${period})`,
          expected: expRev,
          actual: effContRevSlot.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Volume (${teu.value.toLocaleString("en-US")} ${containerUnit}) × Avg Freight Rate (${formatLogisticsMoney(rateTeu.value, sheetCcy)}/${containerUnit}) = ${formatLogisticsMoney(expRev, sheetCcy)} vs Freight Revenue ${formatLogisticsMoney(effContRevSlot.value, sheetCcy)}.`,
          refs: dedupRefs([teu.ref!, rateTeu.ref!, effContRevSlot.ref!]),
        });
      }

      // 6. Bunker Fuel % of Voyage / Container / Freight Revenue Proof (RT63-05: match bunkerShare label to exact revenue denominator!)
      const bunkerLbl = bestRowByKey.get("BUNKER_SHARE")?.label ?? "";
      const prefersCont = /\b(?:container|liner|ocean\s+freight)\b/i.test(bunkerLbl);
      const prefersFrt = /\b(?:total\s+freight|freight)\b/i.test(bunkerLbl) && !/\bvoyage\b/i.test(bunkerLbl) && !prefersCont;
      const effTopRevSlot = prefersCont
        ? contRev.value !== undefined
          ? contRev
          : frtRev.value !== undefined
            ? frtRev
            : voyRev
        : prefersFrt
          ? frtRev.value !== undefined
            ? frtRev
            : contRev.value !== undefined
              ? contRev
              : voyRev
          : voyRev.value !== undefined
            ? voyRev
            : contRev.value !== undefined
              ? contRev
              : frtRev;
      const effTopRevBlocked = Boolean(effTopRevSlot.err);
      let bunkerShareFailed = false;
      if (bunker.value !== undefined && effTopRevSlot.value !== undefined && effTopRevSlot.value > 0 && bunkerShare.value !== undefined && !bunker.err && !effTopRevBlocked && !bunkerShare.err) {
        hasMaritimeSignals = true;
        const bMag = Math.abs(bunker.value);
        const expShare = bMag / effTopRevSlot.value;
        const variance = bunkerShare.value - expShare;
        const tol = pctTol(expShare);
        const passed = Math.abs(variance) <= tol;
        if (!passed) bunkerShareFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_BUNKER_SHARE_PROOF",
          label: `Bunker Fuel % of Revenue Proof (${period})`,
          expected: expShare,
          actual: bunkerShare.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Bunker Fuel (${formatLogisticsMoney(bMag, sheetCcy)}) / Revenue (${formatLogisticsMoney(effTopRevSlot.value, sheetCcy)}) = ${fmtPct(expShare)} vs reported ${fmtPct(bunkerShare.value)}.`,
          refs: dedupRefs([bunker.ref!, effTopRevSlot.ref!, bunkerShare.ref!]),
        });
      }

      // 7. Class I Rail RTM × Yield = Freight Revenue Proof
      if (rtm.value !== undefined && yieldRtm.value !== undefined && frtRev.value !== undefined && !rtm.err && !yieldRtm.err && !frtRev.err) {
        hasRailLtlSignals = true;
        const expRailRev = rtm.value * yieldRtm.value;
        const variance = frtRev.value - expRailRev;
        const tol = moneyTol(expRailRev, frtRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_RAIL_RTM_REV_PROOF",
          label: `Class I Rail RTM × Yield Revenue Proof (${period})`,
          expected: expRailRev,
          actual: frtRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `RTMs (${rtm.value.toLocaleString("en-US")}) × Yield (${formatLogisticsMoney(yieldRtm.value, sheetCcy)}/RTM) = ${formatLogisticsMoney(expRailRev, sheetCcy)} vs Freight Revenue ${formatLogisticsMoney(frtRev.value, sheetCcy)}.`,
          refs: dedupRefs([rtm.ref!, yieldRtm.ref!, frtRev.ref!]),
        });
      }

      // 8. LTL Shipments × Revenue per Shipment Proof
      if (ltlShip.value !== undefined && ltlRevShip.value !== undefined && frtRev.value !== undefined && !ltlShip.err && !ltlRevShip.err && !frtRev.err) {
        hasRailLtlSignals = true;
        const expLtlRev = ltlShip.value * ltlRevShip.value;
        const variance = frtRev.value - expLtlRev;
        const tol = moneyTol(expLtlRev, frtRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_LTL_SHIPMENT_REV_PROOF",
          label: `LTL Shipments × Rev/Shipment Proof (${period})`,
          expected: expLtlRev,
          actual: frtRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Shipments (${ltlShip.value.toLocaleString("en-US")}) × Rev/Shipment (${formatLogisticsMoney(ltlRevShip.value, sheetCcy)}) = ${formatLogisticsMoney(expLtlRev, sheetCcy)} vs Freight Revenue ${formatLogisticsMoney(frtRev.value, sheetCcy)}.`,
          refs: dedupRefs([ltlShip.ref!, ltlRevShip.ref!, frtRev.ref!]),
        });
      }

      // 9. LTL Weight (CWT) × Revenue per CWT Proof
      if (ltlCwt.value !== undefined && ltlRevCwt.value !== undefined && frtRev.value !== undefined && !ltlCwt.err && !ltlRevCwt.err && !frtRev.err) {
        hasRailLtlSignals = true;
        const expCwtRev = ltlCwt.value * ltlRevCwt.value;
        const variance = frtRev.value - expCwtRev;
        const tol = moneyTol(expCwtRev, frtRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_LTL_CWT_REV_PROOF",
          label: `LTL Weight (CWT) × Rev/CWT Proof (${period})`,
          expected: expCwtRev,
          actual: frtRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Total CWT (${ltlCwt.value.toLocaleString("en-US")}) × Rev/CWT (${formatLogisticsMoney(ltlRevCwt.value, sheetCcy)}) = ${formatLogisticsMoney(expCwtRev, sheetCcy)} vs Freight Revenue ${formatLogisticsMoney(frtRev.value, sheetCcy)}.`,
          refs: dedupRefs([ltlCwt.ref!, ltlRevCwt.ref!, frtRev.ref!]),
        });
      }

      // 10. Parcel Volume × Revenue per Package Proof
      if (pkgVol.value !== undefined && pkgRev.value !== undefined && frtRev.value !== undefined && !pkgVol.err && !pkgRev.err && !frtRev.err) {
        hasRailLtlSignals = true;
        const expPkgRev = pkgVol.value * pkgRev.value;
        const variance = frtRev.value - expPkgRev;
        const tol = moneyTol(expPkgRev, frtRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_PARCEL_ADV_REV_PROOF",
          label: `Parcel Volume × Rev/Package Proof (${period})`,
          expected: expPkgRev,
          actual: frtRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Packages (${pkgVol.value.toLocaleString("en-US")}) × Rev/Package (${formatLogisticsMoney(pkgRev.value, sheetCcy)}) = ${formatLogisticsMoney(expPkgRev, sheetCcy)} vs Revenue ${formatLogisticsMoney(frtRev.value, sheetCcy)}.`,
          refs: dedupRefs([pkgVol.ref!, pkgRev.ref!, frtRev.ref!]),
        });
      }

      // 11. Operating Ratio Proof: |Operating Expenses| / Total Revenue (Rail / LTL / Parcel #1 KPI!)
      const effRevForOr = frtRev.value !== undefined ? frtRev : contRev.value !== undefined ? contRev : voyRev;
      const effRevForOrBlocked = Boolean(
        frtRev.err ||
          (frtRev.value === undefined && contRev.err) ||
          (frtRev.value === undefined && contRev.value === undefined && voyRev.err),
      );
      let orProofFailed = false;
      if (opRatio.value !== undefined && opExp.value !== undefined && effRevForOr.value !== undefined && effRevForOr.value > 0 && !opRatio.err && !opExp.err && !effRevForOrBlocked) {
        hasRailLtlSignals = true;
        const opExpMag = Math.abs(opExp.value);
        const expOr = opExpMag / effRevForOr.value;
        const variance = opRatio.value - expOr;
        const tol = pctTol(expOr);
        const passed = Math.abs(variance) <= tol;
        if (!passed) orProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_OPERATING_RATIO_PROOF",
          label: `Freight Operating Ratio Proof (${period})`,
          expected: expOr,
          actual: opRatio.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Operating Expenses (${formatLogisticsMoney(opExpMag, sheetCcy)}) / Revenue (${formatLogisticsMoney(effRevForOr.value, sheetCcy)}) = ${fmtPct(expOr)} vs reported Operating Ratio ${fmtPct(opRatio.value)}.`,
          refs: dedupRefs([opExp.ref!, effRevForOr.ref!, opRatio.ref!]),
        });
      }

      // 12. Operating Ratio + Operating Margin = 100% Complement Proof
      const effOrVal =
        orProofFailed && opExp.value !== undefined && effRevForOr.value !== undefined && effRevForOr.value > 0
          ? Math.abs(opExp.value) / effRevForOr.value
          : opRatio.value;
      if (effOrVal !== undefined && opMargin.value !== undefined && !opRatio.err && !opMargin.err) {
        const expOm = 1.0 - effOrVal;
        const variance = opMargin.value - expOm;
        const tol = pctTol(expOm);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_OP_MARGIN_OR_PROOF",
          label: `Operating Ratio ↔ Operating Margin Proof (${period})`,
          expected: expOm,
          actual: opMargin.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `100% − Operating Ratio (${fmtPct(effOrVal)}) = ${fmtPct(expOm)} vs Operating Margin ${fmtPct(opMargin.value)}.`,
          refs: dedupRefs([opRatio.ref, opMargin.ref!].filter((r): r is LogisticsCellRef => Boolean(r))),
        });
      }

      // 13. Logistics EBITDA Margin Proof: EBITDA / Total Revenue
      let ebitdaMarginFailed = false;
      if (ebitdaMargin.value !== undefined && ebitda.value !== undefined && effRevForOr.value !== undefined && effRevForOr.value > 0 && !ebitdaMargin.err && !ebitda.err && !effRevForOrBlocked) {
        const expEm = ebitda.value / effRevForOr.value;
        const variance = ebitdaMargin.value - expEm;
        const tol = pctTol(expEm);
        const passed = Math.abs(variance) <= tol;
        if (!passed) ebitdaMarginFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_EBITDA_MARGIN_PROOF",
          label: `Logistics EBITDA Margin Proof (${period})`,
          expected: expEm,
          actual: ebitdaMargin.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `EBITDA (${formatLogisticsMoney(ebitda.value, sheetCcy)}) / Revenue (${formatLogisticsMoney(effRevForOr.value, sheetCcy)}) = ${fmtPct(expEm)} vs reported ${fmtPct(ebitdaMargin.value)}.`,
          refs: dedupRefs([ebitda.ref!, effRevForOr.ref!, ebitdaMargin.ref!]),
        });
      }

      // Implied values for 5 Independent AMBER Watches (prefer computed over failed reported proofs)
      const computedOr =
        opExp.value !== undefined && effRevForOr.value !== undefined && effRevForOr.value > 0 && !opExp.err && !effRevForOrBlocked
          ? Math.abs(opExp.value) / effRevForOr.value
          : undefined;
      const impliedOr = orProofFailed ? computedOr : opRatio.value !== undefined ? opRatio.value : computedOr;

      const computedTce =
        voyRev.value !== undefined && voyExp.value !== undefined && opDays.value !== undefined && opDays.value > 0 && !voyRev.err && !voyExp.err && !opDays.err
          ? (voyRev.value - Math.abs(voyExp.value)) / opDays.value
          : undefined;
      const impliedTce = tceFailed ? computedTce : tce.value !== undefined ? tce.value : computedTce;

      const computedVOpexDay =
        vOpex.value !== undefined && ownDays.value !== undefined && ownDays.value > 0 && !vOpex.err && !ownDays.err
          ? Math.abs(vOpex.value) / ownDays.value
          : undefined;
      const impliedVOpexDay = vOpexDayFailed ? computedVOpexDay : vOpexDay.value !== undefined ? vOpexDay.value : computedVOpexDay;

      const computedFleetUtil =
        !opExceedsCap && opDays.value !== undefined && effAvailDays !== undefined && effAvailDays > 0 && !opDays.err && !availDays.err
          ? opDays.value / effAvailDays
          : undefined;
      const impliedFleetUtil = opExceedsCap
        ? undefined
        : fleetUtilFailed
          ? computedFleetUtil
          : fleetUtil.value !== undefined
            ? fleetUtil.value
            : computedFleetUtil;

      const computedBunkerShare =
        bunker.value !== undefined && effTopRevSlot.value !== undefined && effTopRevSlot.value > 0 && !bunker.err && !effTopRevBlocked
          ? Math.abs(bunker.value) / effTopRevSlot.value
          : undefined;
      const impliedBunkerShare = bunkerShareFailed ? computedBunkerShare : bunkerShare.value !== undefined ? bunkerShare.value : computedBunkerShare;

      const computedEbitdaMargin =
        ebitda.value !== undefined && effRevForOr.value !== undefined && effRevForOr.value > 0 && !ebitda.err && !effRevForOrBlocked
          ? ebitda.value / effRevForOr.value
          : undefined;
      const impliedEbitdaMargin = ebitdaMarginFailed ? computedEbitdaMargin : ebitdaMargin.value !== undefined ? ebitdaMargin.value : computedEbitdaMargin;

      // RT63-16: Only fire rail/LTL OR watch when an explicit Operating Ratio row exists OR Freight Rev on a non-pure-ocean sheet!
      const allowOrWatch = opRatio.value !== undefined || (frtRev.value !== undefined && voyRev.value === undefined);
      if (allowOrWatch && impliedOr !== undefined && impliedOr > 0.85) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_OR_DETERIORATION_WATCH",
          label: `Operating Ratio Margin Squeeze Watch (${period})`,
          expected: "<= 85.00%",
          actual: impliedOr,
          variance: impliedOr - 0.85,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Freight Operating Ratio reached ${fmtPct(impliedOr)} (> 85% Class I rail / LTL efficiency ceiling) — margin compression / cost inflation risk.`,
          refs: dedupRefs([opExp.ref, effRevForOr.ref, opRatio.ref].filter((r): r is LogisticsCellRef => Boolean(r))),
        });
      }
      if (impliedTce !== undefined && impliedVOpexDay !== undefined && impliedTce < impliedVOpexDay) {
        hasMaritimeSignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_TCE_BREAKEVEN_WATCH",
          label: `Ocean TCE Below Daily Vessel OPEX Watch (${period})`,
          expected: `>= ${formatLogisticsMoney(impliedVOpexDay, sheetCcy)}/day`,
          actual: impliedTce,
          variance: impliedTce - impliedVOpexDay,
          unit: "RATE_DAY",
          status: "WARNING",
          detail: `Time Charter Equivalent (${formatLogisticsMoney(impliedTce, sheetCcy)}/day) is below Daily Vessel OPEX (${formatLogisticsMoney(impliedVOpexDay, sheetCcy)}/day) — cash-burning charter rate.`,
          refs: dedupRefs([tce.ref, vOpexDay.ref, voyRev.ref, voyExp.ref, vOpex.ref].filter((r): r is LogisticsCellRef => Boolean(r))),
        });
      }
      if (impliedFleetUtil !== undefined && impliedFleetUtil < 0.8) {
        hasMaritimeSignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_FLEET_UTIL_WATCH",
          label: `Fleet Under-Utilization / Layup Risk Watch (${period})`,
          expected: ">= 80.00%",
          actual: impliedFleetUtil,
          variance: impliedFleetUtil - 0.8,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Fleet utilization dropped to ${fmtPct(impliedFleetUtil)} (< 80% threshold) — elevated vessel idling or spot-market waiting days.`,
          refs: dedupRefs([opDays.ref, availDays.ref, fleetUtil.ref].filter((r): r is LogisticsCellRef => Boolean(r))),
        });
      }
      if (impliedBunkerShare !== undefined && impliedBunkerShare > 0.3) {
        hasMaritimeSignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_BUNKER_SURGE_WATCH",
          label: `Bunker Fuel Cost Surge Watch (${period})`,
          expected: "<= 30.00% of Revenue",
          actual: impliedBunkerShare,
          variance: impliedBunkerShare - 0.3,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Bunker fuel represents ${fmtPct(impliedBunkerShare)} of voyage/freight revenue (> 30% threshold) — IMO 2020 VLSFO / BAF surcharge lag exposure.`,
          refs: dedupRefs([bunker.ref, effTopRevSlot.ref, bunkerShare.ref].filter((r): r is LogisticsCellRef => Boolean(r))),
        });
      }
      if (!dryExceedsOwn && dryDays.value !== undefined && ownDays.value !== undefined && ownDays.value > 0 && !dryDays.err && !ownDays.err && dryDays.value / ownDays.value > 0.15) {
        hasMaritimeSignals = true;
        const dryPct = dryDays.value / ownDays.value;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "LOG_DRYDOCK_SPIKE_WATCH",
          label: `Elevated Drydock / Off-Hire Downtime Watch (${period})`,
          expected: "<= 15.00% of Ownership Days",
          actual: dryPct,
          variance: dryPct - 0.15,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Drydock & off-hire days (${dryDays.value.toLocaleString("en-US")}d) represent ${fmtPct(dryPct)} of ownership days (> 15% threshold) — elevated special-survey / repair downtime.`,
          refs: dedupRefs([dryDays.ref!, ownDays.ref!]),
        });
      }

      const periodMoneyTol = moneyTol(
        Math.max(effRevForOr.value ?? 0, voyRev.value ?? 0, contRev.value ?? 0, 1),
        sheetMoneyScale,
      );

      schedule.push({
        sheet: sheet.name,
        period,
        periodColIdx: pc.colIdx,
        currency: sheetCcy,
        moneyTol: periodMoneyTol,
        ownershipDays: ownDays.value,
        drydockDays: dryDays.value,
        availableDays: effAvailDays,
        operatingDays: opDays.value,
        fleetUtilizationPct: impliedFleetUtil,
        voyageRev: voyRev.value,
        voyageExp: voyExp.value !== undefined ? Math.abs(voyExp.value) : undefined,
        tceRatePerDay: impliedTce,
        vesselOpex: vOpex.value !== undefined ? Math.abs(vOpex.value) : undefined,
        vesselOpexPerDay: impliedVOpexDay,
        teuVolume: teu.value,
        freightRatePerTeu: rateTeu.value,
        containerUnit,
        containerRev: contRev.value,
        bunkerExp: bunker.value !== undefined ? Math.abs(bunker.value) : undefined,
        bunkerSharePct: impliedBunkerShare,
        railRtm: rtm.value,
        railYieldPerRtm: yieldRtm.value,
        ltlShipments: ltlShip.value,
        ltlRevPerShipment: ltlRevShip.value,
        ltlCwt: ltlCwt.value,
        ltlRevPerCwt: ltlRevCwt.value,
        parcelVolume: pkgVol.value,
        parcelRevPerPkg: pkgRev.value,
        freightRev: effRevForOr.value,
        operatingExp: opExp.value !== undefined ? Math.abs(opExp.value) : undefined,
        operatingRatioPct: impliedOr,
        opMarginPct: opMargin.value,
        ebitda: ebitda.value,
        ebitdaMarginPct: impliedEbitdaMargin,
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const currency = options?.currency?.toUpperCase() ?? [...detectedCurrencies][0] ?? "USD";
  if (detectedCurrencies.size > 1) {
    warnings.push(`Multiple sheet currencies detected (${[...detectedCurrencies].join(", ")}); each check and summary metric retains its source currency.`);
  }

  if (checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  const orderedSched = [...schedule].sort((a, b) => periodSortKey(a.period, a.periodColIdx) - periodSortKey(b.period, b.periodColIdx));
  const latestWithCcy = <T>(getter: (s: LogisticsPeriodSchedule) => T | undefined): { value?: T; currency?: string } => {
    for (let i = orderedSched.length - 1; i >= 0; i--) {
      const s = orderedSched[i]!;
      const v = getter(s);
      if (v !== undefined) return { value: v, currency: s.currency };
    }
    return {};
  };

  const latestRev = latestWithCcy((s) => s.freightRev ?? s.voyageRev ?? s.containerRev);
  const latestTce = latestWithCcy((s) => s.tceRatePerDay);
  const latestRateTeu = latestWithCcy((s) => s.freightRatePerTeu);

  const standardLabel =
    hasMaritimeSignals && hasRailLtlSignals
      ? "Maritime Shipping, Class I Rail & Global Freight Logistics Economics"
      : hasMaritimeSignals
        ? "Maritime Ocean Shipping, TCE & Container Liner Economics"
        : "Class I Rail, LTL Trucking & Parcel Logistics Economics";

  const metrics: LogisticsAuditMetrics = {
    standardLabel,
    periodCount: schedule.length,
    latestPeriod: orderedSched[orderedSched.length - 1]?.period,
    latestFreightRev: latestRev.value,
    latestFreightRevCurrency: latestRev.currency,
    latestOperatingRatioPct: latestWithCcy((s) => s.operatingRatioPct).value,
    latestTceRatePerDay: latestTce.value,
    latestTceRateCurrency: latestTce.currency,
    latestVesselOpexPerDay: latestWithCcy((s) => s.vesselOpexPerDay).value,
    latestFreightRatePerTeu: latestRateTeu.value,
    latestFreightRateCurrency: latestRateTeu.currency,
    containerUnit: latestWithCcy((s) => s.containerUnit).value,
    latestFleetUtilizationPct: latestWithCcy((s) => s.fleetUtilizationPct).value,
    latestBunkerSharePct: latestWithCcy((s) => s.bunkerSharePct).value,
    latestEbitdaMarginPct: latestWithCcy((s) => s.ebitdaMarginPct).value,
  };

  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    currency,
    passCount,
    warningCount,
    failCount,
    metrics,
    schedule,
    checks,
    warnings,
  };
}

function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`");
}

export function buildShippingLogisticsAuditMemoMarkdown(
  report: LogisticsAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Maritime Shipping, Freight Logistics & Rail Economics Audit Memo");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / Carrier:** ${mdCell(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Engagement Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Source:** \`${mdCell(report.sourceName)}\``);
  lines.push(`- **Standard:** ${mdCell(report.metrics.standardLabel)}`);
  lines.push(
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  );
  lines.push(
    `- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}${report.metrics.latestPeriod ? ` · **Latest Period:** ${mdCell(report.metrics.latestPeriod)}` : ""}`,
  );
  if (report.metrics.latestFreightRev !== undefined) {
    lines.push(
      `- **Latest Freight / Voyage Revenue:** ${formatLogisticsMoney(report.metrics.latestFreightRev, report.metrics.latestFreightRevCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestOperatingRatioPct !== undefined) {
    lines.push(`- **Operating Ratio (OR):** ${fmtPct(report.metrics.latestOperatingRatioPct)}`);
  }
  if (report.metrics.latestTceRatePerDay !== undefined) {
    lines.push(
      `- **Time Charter Equivalent (TCE):** ${formatLogisticsMoney(report.metrics.latestTceRatePerDay, report.metrics.latestTceRateCurrency ?? report.currency)}/day`,
    );
  }
  if (report.metrics.latestFreightRatePerTeu !== undefined) {
    const cu = report.metrics.containerUnit ?? "TEU";
    lines.push(
      `- **Average Container Freight Rate:** ${formatLogisticsMoney(report.metrics.latestFreightRatePerTeu, report.metrics.latestFreightRateCurrency ?? report.currency)}/${cu}`,
    );
  }
  if (report.metrics.latestFleetUtilizationPct !== undefined) {
    lines.push(`- **Fleet Utilization:** ${fmtPct(report.metrics.latestFleetUtilizationPct)}`);
  }
  if (report.metrics.latestBunkerSharePct !== undefined) {
    lines.push(`- **Bunker Fuel % of Revenue:** ${fmtPct(report.metrics.latestBunkerSharePct)}`);
  }
  if (report.metrics.latestEbitdaMarginPct !== undefined) {
    lines.push(`- **EBITDA Margin:** ${fmtPct(report.metrics.latestEbitdaMarginPct)}`);
  }
  lines.push("");

  if (report.warnings.length > 0) {
    lines.push("## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
    lines.push("");
  }

  lines.push("## Audit Checks");
  lines.push("| ID | Period | Check | Expected | Actual | Cells | Status | Detail |");
  lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
  const fmtVal = (v: number | string, u: LogisticsAuditCheck["unit"], ccy: string): string => {
    if (typeof v === "string") return mdCell(v);
    if (u === "CURRENCY") return formatLogisticsMoney(v, ccy);
    if (u === "PERCENT") return fmtPct(v);
    if (u === "DAYS") return `${v.toLocaleString("en-US", { maximumFractionDigits: 1 })}d`;
    if (u === "RATE_DAY") return `${formatLogisticsMoney(v, ccy)}/day`;
    if (u === "RATE_UNIT") return formatLogisticsMoney(v, ccy);
    return String(v);
  };
  for (const c of report.checks) {
    const cellsStr = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period)} | ${mdCell(c.label)} | ${fmtVal(c.expected, c.unit, c.currency)} | ${fmtVal(c.actual, c.unit, c.currency)} | ${mdCell(cellsStr)} | ${c.status} | ${mdCell(c.detail)} |`,
    );
  }
  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic audit)._`);
  return lines.join("\n");
}
