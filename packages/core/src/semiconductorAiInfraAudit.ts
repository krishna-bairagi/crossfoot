/**
 * Crossfoot v7.0.0 — Commercial Engine #48:
 * Institutional Semiconductor, Foundry, Fab Equipment & AI Data Center Infrastructure Economics Audit Engine
 * (SEMI / WSTS / ASC 330 / ASC 360 / ASHRAE PUE / Hyperscale AI Cluster Economics).
 *
 * Audits real-world 10-K / investor / deal-room schedules (NVIDIA, TSMC, ASML, Broadcom, AMD, Intel Foundry,
 * Micron, SK Hynix, Applied Materials, Equinix, Digital Realty, CoreWeave, Oracle OCI):
 *  1. Foundry Wafer Revenue Proof: Wafer Shipments × Wafer ASP = Wafer Revenue
 *  2. Fab Utilization Rate Proof: Wafer Starts (or Shipments) / Installed Wafer Capacity = Fab Utilization %
 *  3. Wafer Yield / Good Dies Proof: Good Dies Produced / Gross Dies per Wafer (or Total Dies) = Wafer Yield %
 *  4. Semiconductor Book-to-Bill Proof: Net Bookings (Orders) / Billings (or Revenue) = Book-to-Bill Ratio (x)
 *  5. Order Backlog Coverage Proof: Ending Backlog / Annualized Revenue (in Years or Quarters) = Backlog Coverage
 *  6. Semiconductor Gross Margin Proof: (Total Revenue − COGS) / Total Revenue = Gross Margin %
 *  7. CHIPS Act / Gov Grant Net CapEx Proof: Gross CapEx − CapEx Grants / CHIPS Credits = Net CapEx
 *  8. Semiconductor CapEx Intensity Proof: CapEx / Total Revenue = CapEx Intensity %
 *  9. Semiconductor Inventory Days (DIO) Proof: (Inventory / Annualized COGS) × Calendar Days (365/366) = DIO
 * 10. AI Data Center PUE Proof: Total Facility Power (MW) / Critical IT Load Power (MW) = PUE (>= 1.00)
 * 11. AI Cluster Rack Density Proof: Critical IT Load Power (kW) / Deployed AI Racks = Power Density (kW/Rack)
 * 12. AI Data Center Revenue per MW Proof: Annualized AI / Data Center Revenue / Leased (or Critical IT) MW = $/MW-yr (or $/kW-month)
 * 13. AI GPU Cluster IT Load Proof: (Total GPUs × Power per GPU [W or kW]) / 1,000 = GPU IT Load (MW)
 * 14. 5 Independent AMBER Semiconductor & AI Infra Risk Watches:
 *     - SEMI_BOOK_TO_BILL_WATCH (Book-to-Bill < 0.95x — semiconductor down-cycle / order contraction)
 *     - SEMI_FAB_UTIL_WATCH (Fab Utilization < 70% — fixed-overhead fab under-utilization margin drag)
 *     - SEMI_DIO_WATCH (Inventory Days DIO > 120 days — channel inventory glut / ASC 330 obsolescence risk)
 *     - AI_DC_PUE_WATCH (Data Center PUE > 1.50 — AI power efficiency / cooling overhead watch)
 *     - SEMI_WAFER_YIELD_WATCH (Leading-Node Wafer Yield < 70% — scrap cost & yield ramp watch)
 */

import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface SemiCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface SemiAuditCheck {
  id: string;
  sheet: string;
  period: string;
  periodColIdx?: number;
  currency: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance: number;
  unit: "CURRENCY" | "PERCENT" | "RATIO" | "DAYS" | "YEARS" | "QUARTERS" | "KW_RACK" | "MW" | "PRICE_MW" | "PRICE_KW_MO" | "TEXT";
  status: "PASS" | "WARNING" | "FAIL";
  detail: string;
  refs: SemiCellRef[];
}

export interface SemiPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  annualizationFactor: number;
  calendarDays: number;
  moneyTol: number;
  waferShipments?: number; // in actual wafers
  waferCapacity?: number; // in actual wafers (period basis)
  fabUtilizationPct?: number;
  waferAsp?: number; // currency per wafer
  waferRevenue?: number;
  grossDies?: number;
  goodDies?: number;
  waferYieldPct?: number;
  netBookings?: number;
  billings?: number;
  bookToBill?: number;
  orderBacklog?: number;
  backlogCoverageYears?: number;
  totalRevenue?: number;
  cogs?: number;
  grossMarginPct?: number;
  grossCapex?: number;
  chipsGrants?: number;
  netCapex?: number;
  capexIntensityPct?: number;
  inventory?: number;
  dioDays?: number;
  totalFacilityPowerMw?: number;
  criticalItLoadMw?: number;
  leasedPowerMw?: number;
  pue?: number;
  deployedRacks?: number;
  rackDensityKw?: number;
  dcRevenue?: number;
  revPerMwYr?: number;
  revPerKwMo?: number;
  gpuCount?: number;
  powerPerGpuKw?: number;
  gpuItLoadMw?: number;
}

export interface SemiAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestWaferAsp?: number;
  latestWaferAspCurrency?: string;
  latestFabUtilizationPct?: number;
  latestWaferYieldPct?: number;
  latestBookToBill?: number;
  latestGrossMarginPct?: number;
  latestCapexIntensityPct?: number;
  latestDioDays?: number;
  latestPue?: number;
  latestRackDensityKw?: number;
  latestCriticalItLoadMw?: number;
}

export interface SemiAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  currency: string;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: SemiAuditMetrics;
  schedule: SemiPeriodSchedule[];
  checks: SemiAuditCheck[];
  warnings: string[];
}

export interface SemiAuditOptions {
  materiality?: number;
  currency?: string;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/;

export function formatSemiMoney(v: number, ccy = "USD"): string {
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
              : code === "TWD"
                ? "NT$"
                : code === "INR"
                  ? "₹"
                  : code === "CAD"
                    ? "C$"
                    : code === "AUD"
                      ? "A$"
                      : code === "BRL"
                        ? "R$"
                        : code === "SGD"
                          ? "S$"
                          : code === "HKD"
                            ? "HK$"
                            : `${code} `;
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const isZeroDec = code === "JPY" || code === "KRW" || code === "TWD";
  if (abs < (isZeroDec ? 0.5 : 0.005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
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
  if (/\bTWD\b|\bNTD\b|NT\$/i.test(text)) return "TWD";
  if (/\bKRW\b|₩/.test(text)) return "KRW";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bDKK\b/i.test(text)) return "DKK";
  if (/\bNZD\b|NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|MX\$/i.test(text)) return "MXN";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(text)) return "AUD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(text)) return "BRL";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bCNY\b|\bRMB\b/i.test(text)) return "CNY";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(text)) return "SGD";
  if (/\bHKD\b|HK\$/i.test(text)) return "HKD";
  if (/\bUSD\b|US\$|\$/i.test(text)) return "USD";
  return undefined;
}

const CCY_TOK = "(?:(?:US|NT|HK|NZ|MX|C|A|R|S)\\$|[$€£¥₹₩]|USD|TWD|NTD|KRW|JPY|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|INR|CNY|RMB|SGD|HKD|NZD|MXN)";

/** RT60-02: Support per-unit denominators like ($K/wafer), ($M/MW-yr), ($K/kW-mo). */
function inferMoneyScaleFromText(text: string): number | undefined {
  const perUnitOpt = "(?:\\s*\\/\\s*[A-Za-z0-9_-]+)?";
  if (
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(?:actual|exact|unscaled|ones)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s+in\\s+(?:actual|exact|unscaled|ones)\\b`, "i").test(text)
  ) {
    return 1;
  }
  if (
    /\bin\s+billions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?billions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:billions?|B)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*B\\s*\\/`, "i").test(text) ||
    new RegExp(`\\b(?:USD|TWD|NTD|KRW|JPY|EUR|GBP|CHF|CAD|AUD|BRL|INR|CNY|SGD|HKD)\\s+B\\b`, "i").test(text)
  ) {
    return 1e9;
  }
  if (
    /\bin\s+millions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?millions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:millions?|M|MM)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*M\\s*\\/`, "i").test(text) ||
    new RegExp(`\\b(?:USD|TWD|NTD|KRW|JPY|EUR|GBP|CHF|CAD|AUD|BRL|INR|CNY|SGD|HKD)\\s+M\\b`, "i").test(text)
  ) {
    return 1e6;
  }
  if (
    /\bin\s+thousands?\b|\b000s?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?thousands?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:thousands?|K)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*K\\s*\\/`, "i").test(text) ||
    new RegExp(`\\b(?:USD|TWD|NTD|KRW|JPY|EUR|GBP|CHF|CAD|AUD|BRL|INR|CNY|SGD|HKD)\\s+K\\b`, "i").test(text)
  ) {
    return 1e3;
  }
  return undefined;
}

/** RT60-03: Support kwpm/kwpq/kwpy/mwpm anywhere (incl. (12-inch kwpy)), (k wafers/month), and (actual). */
function inferWaferUnitScale(text: string): number | undefined {
  if (/\bwafers?\s+in\s+millions?\b|\bmwp[mqy]\b|\(\s*[^)]*(?:m\s+wafers?|million\s+wafers?)[^)]*\)/i.test(text)) return 1e6;
  if (/\bwafers?\s+in\s+thousands?\b|\bkwp[mqy]\b|\(\s*[^)]*(?:k\s+wafers?(?:\/mo(?:nth)?)?|000s?\s+wafers?|thousand\s+wafers?)[^)]*\)/i.test(text)) return 1e3;
  if (/\bwafers?\s+(?:in\s+)?actual\b|\(\s*(?:wafers?|actual)\s*\)/i.test(text)) return 1;
  return undefined;
}

/** RT60-09: Support (in kW)/(in MW)/(in GW) and (kW)/(MW)/(GW). */
function inferPowerToMwScale(text: string): number | undefined {
  if (/\(\s*(?:in\s+)?gw\s*\)|\b(?:power\s+)?in\s+gw\b|\bin\s+gigawatts?\b/i.test(text)) return 1000;
  if (/\(\s*(?:in\s+)?kw\s*\)|\b(?:power\s+)?in\s+kw\b|\bin\s+kilowatts?\b/i.test(text)) return 0.001;
  if (/\(\s*(?:in\s+)?mw\s*\)|\b(?:power\s+)?in\s+mw\b|\bin\s+megawatts?\b/i.test(text)) return 1;
  return undefined;
}

/** RT60-11: Support standalone (thousands)/(000s)/(millions)/(actual) on GPU & Rack rows. */
function inferCountScale(text: string, unitRe: string): number | undefined {
  if (new RegExp(`\\b${unitRe}\\s+in\\s+millions?\\b|\\(\\s*(?:million|m)\\s+${unitRe}\\s*\\)|\\(\\s*(?:in\\s+)?(?:millions?|m)\\s*\\)`, "i").test(text)) return 1e6;
  if (new RegExp(`\\b${unitRe}\\s+in\\s+thousands?\\b|\\(\\s*(?:thousand|k|000s?)\\s+${unitRe}\\s*\\)|\\(\\s*(?:in\\s+)?(?:thousands?|k|000s?)\\s*\\)`, "i").test(text)) return 1e3;
  if (new RegExp(`\\b${unitRe}\\s+(?:in\\s+)?actual\\b|\\(\\s*(?:${unitRe}|actual)\\s*\\)`, "i").test(text)) return 1;
  return undefined;
}

/** RT60-04: Support no-space power/ratio/duration suffixes ("700W", "1.2kW", "100MW", "0.125GW", "1.25x"). */
function parseNumericWithCurrency(
  cell: XlsxCellModel | undefined,
  opts: { isPercent?: boolean; isDuration?: boolean } = {},
): {
  value: number | undefined;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  inlineUnit?: "YEARS" | "QUARTERS" | "DAYS";
  inlinePowerUnit?: "W" | "KW" | "MW" | "GW";
  hasInlineSuffix?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) return { value: eff };
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^[-–—]+$/.test(s) || /^(?:n\/?a|nm|n\/?m|nil|none)$/i.test(s)) return { value: undefined };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    let inlineUnit: "YEARS" | "QUARTERS" | "DAYS" | undefined;
    if (opts.isDuration) {
      if (/(?:\s|(?<=\d))(?:quarters?|qtrs?\.?)\b/i.test(s)) inlineUnit = "QUARTERS";
      else if (/(?:\s|(?<=\d))(?:years?|yrs?\.?)\b/i.test(s)) inlineUnit = "YEARS";
      else if (/(?:\s|(?<=\d))days?\b/i.test(s)) inlineUnit = "DAYS";
    }
    let inlinePowerUnit: "W" | "KW" | "MW" | "GW" | undefined;
    if (/(?:\s|(?<=\d))gw\b/i.test(s)) inlinePowerUnit = "GW";
    else if (/(?:\s|(?<=\d))mw\b/i.test(s)) inlinePowerUnit = "MW";
    else if (/(?:\s|(?<=\d))kw\b/i.test(s)) inlinePowerUnit = "KW";
    else if (/(?:\s|(?<=\d))(?:watts?|w)\b/i.test(s)) inlinePowerUnit = "W";

    s = s
      .replace(/\b(?:USD|TWD|NTD|KRW|JPY|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|INR|CNY|RMB|SGD|HKD|NZD|MXN)\b/gi, "")
      .replace(/(?:US|NT|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/\/\s*(?:wafer|rack|mw-?yr|mw|kw-?mo(?:nth)?|kw|gpu|year|yr)\b/gi, "")
      .replace(/(?:\s|(?<=\d))(?:years?|yrs?\.?|quarters?|qtrs?\.?|days?|kw|mw|gw|watts?|w|x)\b/gi, "")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/,/g, "").trim();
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
    return { value: v, explicitCcy, hadPercentSign, inlineUnit, inlinePowerUnit, hasInlineSuffix };
  }
  return { value: undefined };
}

/** RT60-01: Respect decimal ratio convention for >100% Fab Util (1.05), CapEx Intensity (1.45), and negative GM (-1.20) while supporting whole-percent (105, 145, -120). */
function normalizeRateValue(
  raw: number,
  cell: XlsxCellModel | undefined,
  hadPercentSign?: boolean,
  minDecimal = -1,
  maxDecimal = 1,
  colUsesWholePct = false,
  colHasDecimalVotes = false,
): number {
  if (hadPercentSign) return raw;
  const nf = (cell?.numFmt ?? "").toLowerCase();
  if (cell?.isPercentFmt || nf.includes("%")) return raw;
  const maxWholePct = Math.max(100, Math.max(Math.abs(minDecimal), Math.abs(maxDecimal)) * 100);
  // If raw is within decimal domain (e.g. 1.05 in [0, 1.3], 1.45 in [0, 5.0], -1.20 in [-2.0, 1.0]) and NOT in a whole-percent column, keep as decimal!
  if (!colUsesWholePct && Math.abs(raw) > 1.0 && raw >= minDecimal && raw <= maxDecimal) {
    // Only convert to % if decimal max <= 1 (standard 0..100% metric like Wafer Yield where 1.05 is impossible as decimal) OR no decimal votes and > maxDecimal
    if (maxDecimal > 1.0 || (raw < 0 && minDecimal < -1.0)) {
      // Heuristic: if colHasDecimalVotes is true OR |raw| <= 5 (e.g. 1.05, 1.45, -1.20, non-integer or small ratio), treat as decimal ratio!
      if (colHasDecimalVotes || Math.abs(raw) <= Math.min(5, Math.max(Math.abs(minDecimal), Math.abs(maxDecimal)))) {
        return raw;
      }
    }
  }
  if (Math.abs(raw) > 1.0 && Math.abs(raw) <= maxWholePct) return raw / 100;
  if (colUsesWholePct && Math.abs(raw) === 1.0) return raw / 100;
  return raw;
}

function isPeriodHeaderCell(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 60) return false;
  if (/^(?:FY\s*)?(?:19|20)\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^FY\s*['’]?\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^(?:Q[1-4]|[1-4]Q)\s*['’]?(?:19|20)?\d{2}(?:\s*(?:YTD|[AEPF]))?$/i.test(t)) return true;
  if (/^(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q[1-4]|[1-4]Q|H[12]|[12]H|YTD(?:\s*Q[1-4])?)$/i.test(t)) return true;
  if (/^(?:H[12]|[12]H|3M|6M|9M|12M|LTM|TTM)\s*['’]?(?:19|20)?\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^(?:Three|Six|Nine|Twelve)\s+Months?\s+Ended\b/i.test(t)) return true;
  if (/^(?:Year|Quarter)\s+Ended\b/i.test(t)) return true;
  return false;
}

function inferAnnualizationFactor(period: string): number {
  const p = period.trim();
  if (/(?:Nine\s+Months?\s+Ended|\b9M(?:\b|\s*['’]?\d{2,4})|\bYTD\s*Q3\b|\bQ3\s*(?:20)?\d{2}\s*YTD\b)/i.test(p)) return 12 / 9;
  if (/(?:Six\s+Months?\s+Ended|\b6M(?:\b|\s*['’]?\d{2,4})|\b(?:H[12]|[12]H)(?:\b|\s*['’]?\d{2,4})|\bYTD\s*Q2\b|\bQ2\s*(?:20)?\d{2}\s*YTD\b)/i.test(p)) return 2;
  if (/\bYTD\s*Q1\b|\bQ1\s*(?:20)?\d{2}\s*YTD\b/i.test(p)) return 4;
  if (
    !(/\bYTD\b/i.test(p)) &&
    /(?:Three\s+Months?\s+Ended|\b3M(?:\b|\s*['’]?\d{2,4})|\b(?:Q[1-4]|[1-4]Q)(?:\b|\s*['’]?\d{2,4})|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q[1-4]|[1-4]Q)\b)/i.test(
      p,
    )
  ) {
    return 4;
  }
  return 1;
}

function inferCalendarDays(period: string): number {
  const yrM = period.match(/(?:19|20)\d{2}/);
  let yr = yrM ? Number(yrM[0]) : 2025;
  if (!yrM) {
    const sm = period.match(/(?:FY|Q[1-4]|[1-4]Q|H[12]|[12]H|3M|6M|9M)\s*['’]?(\d{2})(?!\d)/i);
    if (sm) yr = 2000 + Number(sm[1]);
  }
  const isLeap = (yr % 4 === 0 && yr % 100 !== 0) || yr % 400 === 0;
  return isLeap ? 366 : 365;
}

function periodSortKey(period: string, idx: number): number {
  const yrM = period.match(/(?:19|20)\d{2}/);
  let yr = yrM ? Number(yrM[0]) : 0;
  if (!yr) {
    const shortM = period.match(/(?:FY|Q[1-4]|[1-4]Q|H[12]|[12]H|3M|6M|9M)\s*['’]?(\d{2})(?!\d)/i);
    if (shortM) yr = 2000 + Number(shortM[1]);
  }
  let sub = 12;
  if (/(?:(?:^|[^0-9A-Za-z])(?:Q1|1Q)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*Q1\b|\b3M\s*Mar|\bMarch\b)/i.test(period)) {
    sub = 3;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q2|2Q|H1|1H)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q2|H1)\b|\b6M(?:\b|\d{2,4})|\bJune\b)/i.test(
      period,
    )
  ) {
    sub = 6;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q3|3Q|9M)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*Q3\b|\bSeptember\b)/i.test(
      period,
    )
  ) {
    sub = 9;
  }
  return yr * 100 + sub + idx * 0.001;
}

type SemiKey =
  | "WAFER_SHIPMENTS"
  | "WAFER_CAPACITY"
  | "FAB_UTILIZATION"
  | "WAFER_ASP"
  | "WAFER_REVENUE"
  | "GROSS_DIES"
  | "GOOD_DIES"
  | "WAFER_YIELD"
  | "NET_BOOKINGS"
  | "BILLINGS"
  | "BOOK_TO_BILL"
  | "ORDER_BACKLOG"
  | "BACKLOG_COVERAGE"
  | "TOTAL_REVENUE"
  | "COGS"
  | "GROSS_MARGIN"
  | "GROSS_CAPEX"
  | "CHIPS_GRANTS"
  | "NET_CAPEX"
  | "CAPEX_INTENSITY"
  | "INVENTORY"
  | "DIO_DAYS"
  | "TOTAL_FACILITY_POWER_MW"
  | "CRITICAL_IT_LOAD_MW"
  | "LEASED_POWER_MW"
  | "PUE"
  | "DEPLOYED_RACKS"
  | "RACK_DENSITY_KW"
  | "DC_REVENUE"
  | "REV_PER_MW_YR"
  | "REV_PER_KW_MO"
  | "GPU_COUNT"
  | "POWER_PER_GPU_KW"
  | "GPU_IT_LOAD_MW";

interface ClassifiedSemiRow {
  key: SemiKey;
  priority: number;
  waferPeriodicity?: "MONTHLY" | "QUARTERLY" | "ANNUAL" | "PERIOD";
  backlogUnit?: "YEARS" | "QUARTERS";
  gpuPowerUnit?: "W" | "KW";
}

function classifySemiRow(labelRaw: string): ClassifiedSemiRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;
  const lClean = l
    .replace(
      /\(\s*(?:(?:(?:US|NT|HK|NZ|MX|C|A|R|S)\$|[$€£¥₹₩]|USD|TWD|NTD|KRW|JPY|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|INR|CNY|RMB|SGD|HKD)\s*(?:in\s+(?:billions?|millions?|thousands?|actual)|[BMK])?|in\s+(?:billions?|millions?|thousands?|actual)|000s?|actual|exact|unscaled|%|x|days?|years?|yrs?\.?|quarters?|qtrs?\.?|mw|kw|gw|w|watts?|kw\s*\/\s*rack|wafers?|kwpm|kwpq|kwpy|m\s+wafers?|k\s+wafers?|gpus?|racks?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  if (/\b(?:guidance|consensus|budget|forecast\s+range|benchmark|target\s+range|note\s+\d|yoy\s+change|bps|basis\s+points?|variance|delta\s+vs)\b/i.test(l)) {
    return null;
  }

  const isTotal = /\b(?:total|consolidated|combined|global|worldwide|blended|fleet-?wide|fab-?wide)\b/i.test(l);
  const isSegment = /\b(?:3nm\s+only|5nm\s+only|7nm\s+only|legacy\s+node|mature\s+node|single\s+fab)\b/i.test(l);
  const prio = isTotal && !isSegment ? 3 : isSegment ? 1 : 2;

  // 1. Foundry Wafer Shipments, Capacity, Utilization, ASP, Revenue & Yield
  if (/\b(?:wafer\s+asp|average\s+selling\s+price\s+per\s+wafer|blended\s+wafer\s+price|revenue\s+per\s+wafer)\b/i.test(lClean)) {
    return { key: "WAFER_ASP", priority: prio };
  }
  if (/\b(?:wafer\s+(?:revenues?|sales)|foundry\s+(?:wafer\s+)?(?:revenues?|sales))\b/i.test(lClean) && !/(?:per\s+wafer|\/\s*wafer|%|margin|growth)/i.test(l)) {
    return { key: "WAFER_REVENUE", priority: prio };
  }
  if (/\b(?:fab|foundry|wafer)\s+utilization(?:\s+rate)?\b/i.test(lClean)) {
    return { key: "FAB_UTILIZATION", priority: prio };
  }
  const inferWaferPeriodicity = (txt: string): "MONTHLY" | "QUARTERLY" | "ANNUAL" | "PERIOD" => {
    if (/\b(?:kwpm|mwpm|wpm|per\s+month|monthly)\b|\/\s*mo(?:nth)?\b/i.test(txt)) return "MONTHLY";
    if (/\b(?:kwpq|mwpq|wpq|per\s+quarter|quarterly)\b|\/\s*qtr\b/i.test(txt)) return "QUARTERLY";
    if (/\b(?:kwpy|mwpy|wpy|per\s+year|annual(?:ized)?)\b|\/\s*(?:yr|year)\b/i.test(txt)) return "ANNUAL";
    return "PERIOD";
  };
  if (/\b(?:installed\s+wafer\s+capacity|wafer\s+(?:fab\s+)?capacity|foundry\s+capacity|300mm\s+(?:equiv(?:alent)?\s+)?capacity)\b/i.test(lClean) && !/\b(?:utilization|%|rate|factor)\b/i.test(l)) {
    return { key: "WAFER_CAPACITY", priority: prio, waferPeriodicity: inferWaferPeriodicity(l) };
  }
  if (/\b(?:wafer\s+(?:shipments?|starts?|volume|output)|12-?inch\s+(?:equiv(?:alent)?\s+)?wafers?\s+shipped|300mm\s+(?:equiv(?:alent)?\s+)?wafers?\s+shipped)\b/i.test(lClean) && !/\b(?:revenue|sales|asp|price|capacity|utilization|yield|%)\b/i.test(l)) {
    return { key: "WAFER_SHIPMENTS", priority: prio, waferPeriodicity: inferWaferPeriodicity(l) };
  }
  if (/\b(?:wafer\s+yield|die\s+yield|manufacturing\s+yield|leading[- ]node\s+yield|foundry\s+yield)\b/i.test(lClean)) {
    return { key: "WAFER_YIELD", priority: prio };
  }
  if (/\b(?:good\s+dies?(?:\s+per\s+wafer|\s+produced)?|net\s+good\s+dies?|yielding\s+dies?)\b/i.test(lClean) && !/\b(?:%|yield|rate)\b/i.test(l)) {
    return { key: "GOOD_DIES", priority: prio };
  }
  if (/\b(?:gross\s+dies?(?:\s+per\s+wafer)?|total\s+dies?(?:\s+per\s+wafer)?)\b/i.test(lClean) && !/\b(?:good|%|yield|rate)\b/i.test(l)) {
    return { key: "GROSS_DIES", priority: prio };
  }

  // 2. Book-to-Bill & Order Backlog Coverage
  if (/\b(?:book[- ]to[- ]bill(?:\s+ratio)?)\b/i.test(lClean)) {
    return { key: "BOOK_TO_BILL", priority: prio };
  }
  if (/\b(?:net\s+bookings?|system\s+bookings?|equipment\s+bookings?|new\s+orders?|semiconductor\s+bookings?)\b/i.test(lClean) && !/\b(?:ratio|to[- ]bill|%|growth)\b/i.test(l)) {
    return { key: "NET_BOOKINGS", priority: prio };
  }
  if (/\b(?:net\s+)?(?:system\s+|equipment\s+|semiconductor\s+)?billings?\b/i.test(lClean) && !/\b(?:ratio|book[- ]to|%|growth|deferred)\b/i.test(l)) {
    return { key: "BILLINGS", priority: prio };
  }
  if (/\b(?:backlog\s+coverage|order\s+backlog\s+coverage|backlog\s+runway)\b/i.test(lClean)) {
    const backlogUnit: "YEARS" | "QUARTERS" = /\b(?:quarters?|qtrs?\.?)\b/i.test(l) ? "QUARTERS" : "YEARS";
    return { key: "BACKLOG_COVERAGE", priority: prio, backlogUnit };
  }
  if (/\b(?:ending\s+|total\s+|system\s+|equipment\s+)?(?:order\s+)?backlog\b/i.test(lClean) && !/\b(?:coverage|runway|ratio|%|growth)\b/i.test(l)) {
    return { key: "ORDER_BACKLOG", priority: prio };
  }

  // 3. AI Data Center Infrastructure: PUE, Critical IT MW, Rack Density, $/MW-yr, $/kW-mo, GPU Cluster Power
  if (/\b(?:power\s+usage\s+effectiveness|\bpue\b)\b/i.test(lClean)) {
    return { key: "PUE", priority: prio };
  }
  if (/\b(?:total\s+facility\s+power|gross\s+facility\s+power|total\s+data\s+center\s+power|utility\s+power\s+draw)\b/i.test(lClean) && !/\b(?:pue|density|per\s+rack|price|revenue|cost)\b/i.test(l)) {
    return { key: "TOTAL_FACILITY_POWER_MW", priority: prio };
  }
  if (/\b(?:gpu\s+(?:cluster\s+)?(?:it\s+)?(?:load|power)|accelerator\s+(?:it\s+)?power)\b/i.test(lClean) && !/\b(?:per\s+gpu|tdp|pue|density)\b/i.test(l)) {
    return { key: "GPU_IT_LOAD_MW", priority: prio };
  }
  if (/\b(?:critical\s+it\s+(?:load|power)|it\s+load\s+power|critical\s+power\s+capacity|deployed\s+it\s+power)\b/i.test(lClean) && !/\b(?:pue|density|per\s+rack|price|revenue|gpu)\b/i.test(l)) {
    return { key: "CRITICAL_IT_LOAD_MW", priority: prio };
  }
  if (/\b(?:leased\s+(?:it\s+)?(?:power|mw|capacity)|billed\s+(?:it\s+)?(?:power|mw)|contracted\s+(?:it\s+)?(?:power|mw))\b/i.test(lClean) && !/\b(?:revenue|price|per\s+mw|per\s+kw)\b/i.test(l)) {
    return { key: "LEASED_POWER_MW", priority: prio };
  }
  if (/\b(?:(?:ai\s+|average\s+)?rack\s+(?:power\s+)?density|power\s+density|kw\s+per\s+rack)\b/i.test(lClean)) {
    return { key: "RACK_DENSITY_KW", priority: prio };
  }
  if (/\b(?:deployed\s+(?:ai\s+)?(?:racks?|cabinets?)|total\s+(?:ai\s+)?(?:racks?|cabinets?)|active\s+(?:ai\s+)?(?:racks?|cabinets?)|server\s+racks?)\b/i.test(lClean) && !/\b(?:density|power|kw|revenue|per\s+rack)\b/i.test(l)) {
    return { key: "DEPLOYED_RACKS", priority: prio };
  }
  if (/\b(?:revenue\s+per\s+kw[- ]?month|monthly\s+revenue\s+per\s+kw|pricing\s+per\s+kw[- ]?month)\b|(?:^|[\s(])\$\s*[KMB]?\s*\/\s*kw[- ]?mo/i.test(l)) {
    return { key: "REV_PER_KW_MO", priority: prio };
  }
  if (/\b(?:(?:annual(?:ized)?\s+)?revenue\s+per\s+mw|ai\s+revenue\s+per\s+mw|data\s+center\s+revenue\s+per\s+mw)\b|(?:^|[\s(])\$\s*[KMB]?\s*\/\s*mw/i.test(l)) {
    return { key: "REV_PER_MW_YR", priority: prio };
  }
  if (/\b(?:(?:ai\s+|gpu\s+|colocation\s+|cloud\s+)?data\s+center\s+revenues?|ai\s+compute\s+revenues?|ai\s+infrastructure\s+revenues?)\b/i.test(lClean) && !/(?:per\s+mw|per\s+kw|\/\s*mw|\/\s*kw|%|margin|growth)/i.test(l)) {
    return { key: "DC_REVENUE", priority: prio };
  }
  if (/\b(?:power\s+per\s+gpu|gpu\s+tdp|tdp\s+per\s+gpu|accelerator\s+power\s+draw|watts?\s+per\s+gpu)\b/i.test(lClean)) {
    const gpuPowerUnit: "W" | "KW" = /(?:^|[\s(\d])(?:kw|kilowatts?)\b/i.test(l) ? "KW" : "W";
    return { key: "POWER_PER_GPU_KW", priority: prio, gpuPowerUnit };
  }
  if (/\b(?:total\s+gpus?|deployed\s+gpus?|ai\s+accelerators?|gpu\s+count|active\s+gpus?)\b/i.test(lClean) && !/\b(?:power|tdp|watts?|kw|mw|revenue|utilization|price)\b/i.test(l)) {
    return { key: "GPU_COUNT", priority: prio };
  }

  // 4. Semiconductor CapEx, CHIPS Grants, Gross Margin & DIO
  if (/\b(?:capex\s+intensity|capital\s+intensity|capex\s+(?:as\s+(?:a\s+)?%)?\s*of\s+revenue)\b/i.test(lClean)) {
    return { key: "CAPEX_INTENSITY", priority: prio };
  }
  if (/\b(?:chips\s+(?:act\s+)?(?:grants?|credits?|subsidies?)|government\s+capex\s+grants?|fab\s+grants?\s+and\s+credits?|investment\s+tax\s+credits?\s+\(§?48d\))\b/i.test(lClean) && !/\b(?:%|rate)\b/i.test(l)) {
    return { key: "CHIPS_GRANTS", priority: prio };
  }
  if (/\b(?:net\s+(?:capital\s+expenditures?|capex)|net\s+fab\s+capex)\b/i.test(lClean) && !/\b(?:%|intensity|ratio)\b/i.test(l)) {
    return { key: "NET_CAPEX", priority: prio };
  }
  if (/\b(?:gross\s+(?:capital\s+expenditures?|capex)|total\s+(?:capital\s+expenditures?|capex)|fab\s+capex|capital\s+expenditures?|capex)\b/i.test(lClean) && !/\b(?:net|%|intensity|ratio|grant|credit)\b/i.test(l)) {
    return { key: "GROSS_CAPEX", priority: prio };
  }
  if (/\b(?:days?\s+inventory\s+outstanding|\bdio\b|inventory\s+days?|days?\s+of\s+inventory)\b/i.test(lClean)) {
    return { key: "DIO_DAYS", priority: prio };
  }
  if (/\b(?:total\s+|ending\s+|net\s+)?inventor(?:y|ies)\b/i.test(lClean) && !/\b(?:days?|dio|turnover|write|reserve|change|%)\b/i.test(l)) {
    return { key: "INVENTORY", priority: prio };
  }
  // RT60-12: Exclude dollar-denominated "Gross Margin (USD M)" using full CCY_TOK!
  if (
    /\b(?:gross\s+margin|semiconductor\s+gross\s+margin|foundry\s+gross\s+margin)\b/i.test(lClean) &&
    !new RegExp(`\\(\\s*${CCY_TOK}|\\bin\\s+(?:millions?|billions?|thousands?)\\b`, "i").test(l)
  ) {
    return { key: "GROSS_MARGIN", priority: prio };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|revenues?|sales)|\bcogs\b)\b/i.test(lClean) && !/\b(?:%|margin|ratio)\b/i.test(l)) {
    return { key: "COGS", priority: prio };
  }
  if (/\b(?:total\s+|consolidated\s+|net\s+)?revenues?\b/i.test(lClean) && !/\b(?:wafer|data\s+center|ai\s+|per\s+|growth|%|deferred|cost\s+of)\b/i.test(l)) {
    return { key: "TOTAL_REVENUE", priority: prio };
  }

  return null;
}

// RT60-07: Remove standalone BOOK_TO_BILL so Defense/Aerospace/Industrial/SaaS workbooks never false-positive!
const STRONG_SEMI_ANCHOR_KEYS = new Set<SemiKey>([
  "WAFER_SHIPMENTS",
  "WAFER_CAPACITY",
  "FAB_UTILIZATION",
  "WAFER_ASP",
  "WAFER_REVENUE",
  "GROSS_DIES",
  "GOOD_DIES",
  "WAFER_YIELD",
  "CHIPS_GRANTS",
  "TOTAL_FACILITY_POWER_MW",
  "CRITICAL_IT_LOAD_MW",
  "LEASED_POWER_MW",
  "PUE",
  "DEPLOYED_RACKS",
  "RACK_DENSITY_KW",
  "DC_REVENUE",
  "REV_PER_MW_YR",
  "REV_PER_KW_MO",
  "GPU_COUNT",
  "POWER_PER_GPU_KW",
  "GPU_IT_LOAD_MW",
]);

function dedupRefs(refs: SemiCellRef[]): SemiCellRef[] {
  const seen = new Set<string>();
  const out: SemiCellRef[] = [];
  for (const r of refs) {
    const k = `${r.sheet}!${r.address}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(r);
    }
  }
  return out;
}

export function runSemiconductorAiInfraAudit(
  input: { pdfModel?: PdfExtractionResult; xlsxModel?: XlsxWorkbookModel },
  options?: SemiAuditOptions,
): SemiAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: SemiAuditCheck[] = [];
  const schedule: SemiPeriodSchedule[] = [];

  const emptyMetrics: SemiAuditMetrics = {
    standardLabel: "SEMI / ASHRAE Semiconductor, Foundry & AI Data Center Infrastructure",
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
  const nextId = () => `SEMI-${checkIdx++}`;
  const detectedCurrencies = new Set<string>();
  let hasFoundrySignals = false;
  let hasAiDcSignals = false;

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

    // Best-fit header scanner (rows 1..9 — highest period-header count wins!)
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

    // Header-only bannerText (rows 1..headerRowIdx — NEVER data rows!)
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

    const isNonSemiBanner =
      /\b(?:reit|nareit|epra|same-?store\s+noi|basel\s+iii|cet1|airline|aviation|rasm|casm|telecom|arpu|revpar|usali|gmv|same-?store\s+sales|proved\s+reserves|smog|ferc|asc\s*980|rate\s+base|capacity\s+factor|asc\s+944|ifrs\s+17|pharma(?:ceutical)?|biotech|rnpv|gross[- ]to[- ]net|patent\s+cliff|grocery|apparel|aerospace|defense|industrial|machinery|consulting|saas|software)\b/i.test(
        bannerText,
      );
    const hasSemiBannerAnchor =
      /\b(?:semiconductor|foundry|fab\b|wafer|euv|lithography|chipmaker|chips\s+act|gpu\s+cluster|ai\s+data\s+center|ai\s+infrastructure|hyperscale|colocation|\bpue\b|tsmc|asml|nvidia|micron|broadcom|hynix|coreweave|equinix)\b/i.test(
        bannerText,
      );

    const sheetCcy = options?.currency?.toUpperCase() ?? inferCurrencyFromText(bannerText) ?? "USD";
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetWaferScale = inferWaferUnitScale(bannerText) ?? 1;
    const sheetPowerScale = inferPowerToMwScale(bannerText) ?? 1;
    const sheetGpuScale = inferCountScale(bannerText, "gpus?") ?? 1;
    const sheetRackScale = inferCountScale(bannerText, "racks?") ?? 1;

    interface MappedRow {
      rowIdx: number;
      label: string;
      key: SemiKey;
      priority: number;
      waferPeriodicity?: "MONTHLY" | "QUARTERLY" | "ANNUAL" | "PERIOD";
      backlogUnit?: "YEARS" | "QUARTERS";
      gpuPowerUnit?: "W" | "KW";
      sectionMoneyScale?: number;
      sectionWaferScale?: number;
      sectionPowerScale?: number;
    }

    const mappedRows: MappedRow[] = [];
    const distinctKeys = new Set<SemiKey>();
    const strongAnchorsFound = new Set<SemiKey>();
    let activeSectionMoneyScale: number | undefined;
    let activeSectionWaferScale: number | undefined;
    let activeSectionPowerScale: number | undefined;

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
        const sw = inferWaferUnitScale(label);
        const sp = inferPowerToMwScale(label);
        const sm = inferMoneyScaleFromText(label);
        if (sw !== undefined) activeSectionWaferScale = sw;
        if (sp !== undefined) activeSectionPowerScale = sp;
        if (sm !== undefined) activeSectionMoneyScale = sm;
        continue;
      }

      const cls = classifySemiRow(label);
      if (!cls) continue;
      distinctKeys.add(cls.key);
      if (STRONG_SEMI_ANCHOR_KEYS.has(cls.key)) strongAnchorsFound.add(cls.key);
      mappedRows.push({
        rowIdx: r,
        label,
        key: cls.key,
        priority: cls.priority,
        waferPeriodicity: cls.waferPeriodicity,
        backlogUnit: cls.backlogUnit,
        gpuPowerUnit: cls.gpuPowerUnit,
        sectionMoneyScale: activeSectionMoneyScale,
        sectionWaferScale: activeSectionWaferScale,
        sectionPowerScale: activeSectionPowerScale,
      });
    }

    if (distinctKeys.size < 2) continue;
    if (strongAnchorsFound.size === 0 && !hasSemiBannerAnchor) continue;
    if (isNonSemiBanner && !hasSemiBannerAnchor) continue;

    detectedCurrencies.add(sheetCcy);

    const bestRowByKey = new Map<SemiKey, MappedRow>();
    for (const mr of mappedRows) {
      const prev = bestRowByKey.get(mr.key);
      if (!prev || mr.priority > prev.priority) bestRowByKey.set(mr.key, mr);
    }

    const RATE_KEYS = new Set<SemiKey>(["FAB_UTILIZATION", "WAFER_YIELD", "GROSS_MARGIN", "CAPEX_INTENSITY"]);

    for (const pc of periodCols) {
      const period = pc.period;
      const annFactor = inferAnnualizationFactor(period);
      const calDays = inferCalendarDays(period);
      const monthsInPeriod = 12 / annFactor;

      // RT60-01: Widen wholePctVotes ceiling to 500 (supports 105% Fab Util, 145% CapEx Intensity, -120% GM)!
      let wholePctVotes = 0;
      let decimalPctVotes = 0;
      for (const rk of RATE_KEYS) {
        const mr = bestRowByKey.get(rk);
        if (!mr) continue;
        const c = (byRow.get(mr.rowIdx) ?? []).find((x) => x.col === pc.colIdx);
        if (!c || c.isPercentFmt || (c.numFmt ?? "").includes("%")) continue;
        const ev = cellEffectiveValue(c);
        if (typeof ev === "number" && Number.isFinite(ev) && ev !== 0) {
          if (Math.abs(ev) > 5 && Math.abs(ev) <= 500) wholePctVotes++;
          else if (Math.abs(ev) > 0 && Math.abs(ev) < 1) decimalPctVotes++;
        }
      }
      const colUsesWholePct = wholePctVotes > 0 && decimalPctVotes === 0;

      interface ReadSlot {
        value?: number;
        ref?: SemiCellRef;
        err?: string;
        localScale: number;
        backlogUnit?: "YEARS" | "QUARTERS";
      }

      const slots = new Map<SemiKey, ReadSlot>();

      const readKey = (
        key: SemiKey,
        kind: "MONEY" | "UNIT_PRICE" | "RATE" | "RATIO" | "WAFERS" | "POWER_MW" | "COUNT" | "GPU_POWER_KW" | "DURATION",
        opts?: { allowNeg?: boolean; minVal?: number; maxVal?: number; countUnitRe?: string; countSheetScale?: number },
      ): ReadSlot => {
        const mr = bestRowByKey.get(key);
        if (!mr) return { localScale: sheetMoneyScale };
        const rowCells = byRow.get(mr.rowIdx) ?? [];
        const cell = rowCells.find((c) => c.col === pc.colIdx);
        if (!cell) return { localScale: sheetMoneyScale };
        const ref: SemiCellRef = { sheet: sheet.name, address: cell.address, label: mr.label };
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
            detail: `Cell ${sheet.name}!${cell.address} evaluates to Excel error ${err}; dependent Semiconductor/AI Infra proofs halted.`,
            refs: [ref],
          });
          return { ref, err, localScale: sheetMoneyScale };
        }

        const parsed = parseNumericWithCurrency(cell, {
          isPercent: kind === "RATE",
          isDuration: kind === "DURATION",
        });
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
              detail: `${mr.label} (${formatSemiMoney(scaled, sheetCcy)}) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: scaled, ref, localScale };
        }

        if (kind === "UNIT_PRICE") {
          // Unit prices ($/wafer, $/MW-yr, $/kW-mo) default to actual scale unless row explicitly states ($M)
          const rowScale = inferMoneyScaleFromText(mr.label) ?? 1;
          const scaled = parsed.hasInlineSuffix ? parsed.value : parsed.value * rowScale;
          if (scaled < 0) {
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
              detail: `${mr.label} (${formatSemiMoney(scaled, sheetCcy)}) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale: rowScale };
          }
          return { value: scaled, ref, localScale: rowScale };
        }

        if (kind === "RATE") {
          const minV = opts?.minVal ?? -1;
          const maxV = opts?.maxVal ?? 2;
          const rate = normalizeRateValue(
            parsed.value,
            cell,
            parsed.hadPercentSign,
            minV,
            maxV,
            colUsesWholePct,
            decimalPctVotes > 0,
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

        if (kind === "WAFERS") {
          const rowScale = inferWaferUnitScale(mr.label);
          const localScale = rowScale ?? mr.sectionWaferScale ?? sheetWaferScale;
          let wafers = parsed.hasInlineSuffix ? parsed.value : parsed.value * localScale;
          // RT60-03: Convert monthly (kwpm), quarterly (kwpq), and annual (kwpy) wafer quantities cleanly to period basis!
          if (mr.waferPeriodicity === "MONTHLY") wafers *= monthsInPeriod;
          else if (mr.waferPeriodicity === "QUARTERLY") wafers *= 4 / annFactor;
          else if (mr.waferPeriodicity === "ANNUAL") wafers /= annFactor;
          if (wafers < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: wafers,
              variance: wafers,
              unit: "RATIO",
              status: "FAIL",
              detail: `${mr.label} cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: wafers, ref, localScale };
        }

        if (kind === "POWER_MW") {
          const inlineScale =
            parsed.inlinePowerUnit === "GW"
              ? 1000
              : parsed.inlinePowerUnit === "MW"
                ? 1
                : parsed.inlinePowerUnit === "KW"
                  ? 0.001
                  : parsed.inlinePowerUnit === "W"
                    ? 1e-6
                    : undefined;
          const rowScale = inlineScale ?? inferPowerToMwScale(mr.label);
          const localScale = rowScale ?? mr.sectionPowerScale ?? sheetPowerScale;
          const mw = parsed.value * localScale;
          if (mw < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0 MW",
              actual: mw,
              variance: mw,
              unit: "MW",
              status: "FAIL",
              detail: `${mr.label} (${mw.toFixed(2)} MW) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: mw, ref, localScale };
        }

        if (kind === "GPU_POWER_KW") {
          const unit = parsed.inlinePowerUnit === "KW" ? "KW" : parsed.inlinePowerUnit === "W" ? "W" : mr.gpuPowerUnit ?? "W";
          const kw = unit === "W" ? parsed.value / 1000 : parsed.value;
          if (kw <= 0 || kw > 100) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: "0..100 kW/GPU",
              actual: kw,
              variance: kw,
              unit: "RATIO",
              status: "FAIL",
              detail: `Power per GPU (${kw.toFixed(3)} kW) falls outside valid range.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_RANGE", localScale: 1 };
          }
          return { value: kw, ref, localScale: 1 };
        }

        if (kind === "COUNT") {
          const rowScale = opts?.countUnitRe ? inferCountScale(mr.label, opts.countUnitRe) : undefined;
          const localScale = rowScale ?? opts?.countSheetScale ?? 1;
          const cnt = parsed.hasInlineSuffix ? parsed.value : parsed.value * localScale;
          if (cnt < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: cnt,
              variance: cnt,
              unit: "RATIO",
              status: "FAIL",
              detail: `${mr.label} cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: cnt, ref, localScale };
        }

        // RATIO or DURATION
        const minV = opts?.minVal ?? 0;
        const maxV = opts?.maxVal ?? 1e6;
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
            unit: "RATIO",
            status: "FAIL",
            detail: `${mr.label} (${parsed.value}) falls outside valid range [${minV}, ${maxV}].`,
            refs: [ref],
          });
          return { ref, err: "DOMAIN_RANGE", localScale: 1 };
        }
        const backlogUnit =
          parsed.inlineUnit === "QUARTERS" ? "QUARTERS" : parsed.inlineUnit === "YEARS" ? "YEARS" : mr.backlogUnit ?? "YEARS";
        return { value: parsed.value, ref, localScale: 1, backlogUnit };
      };

      // Read all keys
      slots.set("WAFER_SHIPMENTS", readKey("WAFER_SHIPMENTS", "WAFERS"));
      slots.set("WAFER_CAPACITY", readKey("WAFER_CAPACITY", "WAFERS"));
      slots.set("FAB_UTILIZATION", readKey("FAB_UTILIZATION", "RATE", { minVal: 0, maxVal: 1.3 }));
      slots.set("WAFER_ASP", readKey("WAFER_ASP", "UNIT_PRICE"));
      slots.set("WAFER_REVENUE", readKey("WAFER_REVENUE", "MONEY", { allowNeg: false }));
      slots.set("GROSS_DIES", readKey("GROSS_DIES", "COUNT"));
      slots.set("GOOD_DIES", readKey("GOOD_DIES", "COUNT"));
      slots.set("WAFER_YIELD", readKey("WAFER_YIELD", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("NET_BOOKINGS", readKey("NET_BOOKINGS", "MONEY", { allowNeg: false }));
      slots.set("BILLINGS", readKey("BILLINGS", "MONEY", { allowNeg: false }));
      slots.set("BOOK_TO_BILL", readKey("BOOK_TO_BILL", "RATIO", { minVal: 0, maxVal: 20 }));
      slots.set("ORDER_BACKLOG", readKey("ORDER_BACKLOG", "MONEY", { allowNeg: false }));
      slots.set("BACKLOG_COVERAGE", readKey("BACKLOG_COVERAGE", "DURATION", { minVal: 0, maxVal: 100 }));
      slots.set("TOTAL_REVENUE", readKey("TOTAL_REVENUE", "MONEY", { allowNeg: false }));
      slots.set("COGS", readKey("COGS", "MONEY", { allowNeg: true }));
      slots.set("GROSS_MARGIN", readKey("GROSS_MARGIN", "RATE", { minVal: -2.0, maxVal: 1.0 }));
      slots.set("GROSS_CAPEX", readKey("GROSS_CAPEX", "MONEY", { allowNeg: true }));
      slots.set("CHIPS_GRANTS", readKey("CHIPS_GRANTS", "MONEY", { allowNeg: true }));
      slots.set("NET_CAPEX", readKey("NET_CAPEX", "MONEY", { allowNeg: true }));
      slots.set("CAPEX_INTENSITY", readKey("CAPEX_INTENSITY", "RATE", { minVal: 0, maxVal: 5.0 }));
      slots.set("INVENTORY", readKey("INVENTORY", "MONEY", { allowNeg: false }));
      slots.set("DIO_DAYS", readKey("DIO_DAYS", "RATIO", { minVal: 0, maxVal: 2000 }));
      slots.set("TOTAL_FACILITY_POWER_MW", readKey("TOTAL_FACILITY_POWER_MW", "POWER_MW"));
      slots.set("CRITICAL_IT_LOAD_MW", readKey("CRITICAL_IT_LOAD_MW", "POWER_MW"));
      slots.set("LEASED_POWER_MW", readKey("LEASED_POWER_MW", "POWER_MW"));
      slots.set("PUE", readKey("PUE", "RATIO", { minVal: 1.0, maxVal: 5.0 }));
      slots.set("DEPLOYED_RACKS", readKey("DEPLOYED_RACKS", "COUNT", { countUnitRe: "racks?", countSheetScale: sheetRackScale }));
      slots.set("RACK_DENSITY_KW", readKey("RACK_DENSITY_KW", "RATIO", { minVal: 0, maxVal: 2000 }));
      slots.set("DC_REVENUE", readKey("DC_REVENUE", "MONEY", { allowNeg: false }));
      slots.set("REV_PER_MW_YR", readKey("REV_PER_MW_YR", "UNIT_PRICE"));
      slots.set("REV_PER_KW_MO", readKey("REV_PER_KW_MO", "UNIT_PRICE"));
      slots.set("GPU_COUNT", readKey("GPU_COUNT", "COUNT", { countUnitRe: "gpus?", countSheetScale: sheetGpuScale }));
      slots.set("POWER_PER_GPU_KW", readKey("POWER_PER_GPU_KW", "GPU_POWER_KW"));
      slots.set("GPU_IT_LOAD_MW", readKey("GPU_IT_LOAD_MW", "POWER_MW"));

      const get = (k: SemiKey) => slots.get(k)!;
      const moneyTol = (base: number, localScale: number): number => {
        if (options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0) {
          return Math.max(options.materiality, 1e-6 * Math.max(1, Math.abs(base)));
        }
        return Math.max(0.015 * localScale, 0.005 * Math.abs(base));
      };
      const pctTol = (expected: number): number => Math.max(0.0025, 0.005 * Math.abs(expected));

      const wShip = get("WAFER_SHIPMENTS");
      const wCap = get("WAFER_CAPACITY");
      const fabUtil = get("FAB_UTILIZATION");
      const wAsp = get("WAFER_ASP");
      const wRev = get("WAFER_REVENUE");
      const totRev = get("TOTAL_REVENUE");

      // 1. Foundry Wafer Revenue Proof: Wafer Shipments * Wafer ASP = Wafer Revenue
      if (wShip.value !== undefined && wAsp.value !== undefined && wRev.value !== undefined && !wShip.err && !wAsp.err && !wRev.err) {
        hasFoundrySignals = true;
        const expWRev = wShip.value * wAsp.value;
        const variance = wRev.value - expWRev;
        const tol = moneyTol(expWRev, wRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_WAFER_REV_PROOF",
          label: `Foundry Wafer Revenue Proof (${period})`,
          expected: expWRev,
          actual: wRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Wafer Shipments (${wShip.value.toLocaleString("en-US")}) × Wafer ASP (${formatSemiMoney(wAsp.value, sheetCcy)}) = ${formatSemiMoney(expWRev, sheetCcy)} vs reported Wafer Revenue ${formatSemiMoney(wRev.value, sheetCcy)}.`,
          refs: dedupRefs([wShip.ref!, wAsp.ref!, wRev.ref!]),
        });
      }

      // 2. Fab Utilization Rate Proof: Wafer Shipments / Installed Wafer Capacity
      if (wShip.value !== undefined && wCap.value !== undefined && wCap.value > 0 && fabUtil.value !== undefined && !wShip.err && !wCap.err && !fabUtil.err) {
        hasFoundrySignals = true;
        const expUtil = wShip.value / wCap.value;
        const variance = fabUtil.value - expUtil;
        const tol = pctTol(expUtil);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_FAB_UTIL_PROOF",
          label: `Fab Utilization Rate Proof (${period})`,
          expected: expUtil,
          actual: fabUtil.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Wafer Shipments (${wShip.value.toLocaleString("en-US")}) / Capacity (${wCap.value.toLocaleString("en-US")}) = ${fmtPct(expUtil)} vs reported ${fmtPct(fabUtil.value)}.`,
          refs: dedupRefs([wShip.ref!, wCap.ref!, fabUtil.ref!]),
        });
      }

      // 3. Wafer Yield / Good Dies Proof: Good Dies / Gross Dies
      const grossDies = get("GROSS_DIES");
      const goodDies = get("GOOD_DIES");
      const wYield = get("WAFER_YIELD");
      if (goodDies.value !== undefined && grossDies.value !== undefined && grossDies.value > 0 && wYield.value !== undefined && !goodDies.err && !grossDies.err && !wYield.err) {
        hasFoundrySignals = true;
        const expYield = goodDies.value / grossDies.value;
        const variance = wYield.value - expYield;
        const tol = pctTol(expYield);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_DIE_YIELD_PROOF",
          label: `Wafer / Die Yield Proof (${period})`,
          expected: expYield,
          actual: wYield.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Good Dies (${goodDies.value.toLocaleString("en-US")}) / Gross Dies (${grossDies.value.toLocaleString("en-US")}) = ${fmtPct(expYield)} vs reported ${fmtPct(wYield.value)}.`,
          refs: dedupRefs([goodDies.ref!, grossDies.ref!, wYield.ref!]),
        });
      }

      // 4. Semiconductor Book-to-Bill Proof: Net Bookings / Billings (or Total Revenue if Billings omitted)
      const bookings = get("NET_BOOKINGS");
      const billings = get("BILLINGS");
      const btb = get("BOOK_TO_BILL");
      const btbDenomBlocked = billings.err !== undefined || (billings.value === undefined && totRev.err !== undefined);
      const btbDenom = billings.value !== undefined ? billings : totRev;
      if (bookings.value !== undefined && btbDenom.value !== undefined && btbDenom.value > 0 && btb.value !== undefined && !bookings.err && !btb.err && !btbDenomBlocked) {
        hasFoundrySignals = true;
        const expBtb = bookings.value / btbDenom.value;
        const variance = btb.value - expBtb;
        const tol = Math.max(0.015, 0.005 * expBtb);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_BOOK_TO_BILL_PROOF",
          label: `Book-to-Bill Ratio Proof (${period})`,
          expected: expBtb,
          actual: btb.value,
          variance,
          unit: "RATIO",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Net Bookings (${formatSemiMoney(bookings.value, sheetCcy)}) / Billings (${formatSemiMoney(btbDenom.value, sheetCcy)}) = ${expBtb.toFixed(2)}x vs reported ${btb.value.toFixed(2)}x.`,
          refs: dedupRefs([bookings.ref!, btbDenom.ref!, btb.ref!]),
        });
      }

      // 5. Backlog Coverage Proof: Order Backlog / Annualized Revenue (Years or Quarters)
      const backlog = get("ORDER_BACKLOG");
      const backlogCov = get("BACKLOG_COVERAGE");
      const backlogRevBlocked = totRev.err !== undefined || (totRev.value === undefined && billings.err !== undefined);
      const backlogRev = totRev.value !== undefined ? totRev : billings;
      if (backlog.value !== undefined && backlogRev.value !== undefined && backlogRev.value > 0 && backlogCov.value !== undefined && !backlog.err && !backlogCov.err && !backlogRevBlocked) {
        const annRev = backlogRev.value * annFactor;
        const unit = backlogCov.backlogUnit ?? "YEARS";
        const expYrs = backlog.value / annRev;
        const expCov = unit === "QUARTERS" ? expYrs * 4 : expYrs;
        const variance = backlogCov.value - expCov;
        const tol = unit === "QUARTERS" ? Math.max(0.1, 0.01 * expCov) : Math.max(0.05, 0.01 * expCov);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_BACKLOG_COV_PROOF",
          label: `Order Backlog Coverage Proof (${period})`,
          expected: expCov,
          actual: backlogCov.value,
          variance,
          unit,
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Order Backlog (${formatSemiMoney(backlog.value, sheetCcy)}) / Annualized Revenue (${formatSemiMoney(annRev, sheetCcy)}) = ${expCov.toFixed(2)} ${unit.toLowerCase()} vs reported ${backlogCov.value.toFixed(2)} ${unit.toLowerCase()}.`,
          refs: dedupRefs([backlog.ref!, backlogRev.ref!, backlogCov.ref!]),
        });
      }

      // 6. Gross Margin Proof: (Total Revenue - |COGS|) / Total Revenue
      const cogs = get("COGS");
      const gm = get("GROSS_MARGIN");
      const gmRevBlocked = totRev.err !== undefined || (totRev.value === undefined && wRev.err !== undefined);
      const gmRev = totRev.value !== undefined ? totRev : wRev;
      if (gm.value !== undefined && cogs.value !== undefined && gmRev.value !== undefined && gmRev.value > 0 && !gm.err && !cogs.err && !gmRevBlocked) {
        const cogsMag = Math.abs(cogs.value);
        const expGm = (gmRev.value - cogsMag) / gmRev.value;
        const variance = gm.value - expGm;
        const tol = pctTol(expGm);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_GROSS_MARGIN_PROOF",
          label: `Semiconductor Gross Margin Proof (${period})`,
          expected: expGm,
          actual: gm.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `(${formatSemiMoney(gmRev.value, sheetCcy)} − COGS ${formatSemiMoney(cogsMag, sheetCcy)}) / ${formatSemiMoney(gmRev.value, sheetCcy)} = ${fmtPct(expGm)} vs reported ${fmtPct(gm.value)}.`,
          refs: dedupRefs([gmRev.ref!, cogs.ref!, gm.ref!]),
        });
      }

      // 7. CHIPS Act / Gov Grant Net CapEx Proof (RT60-06: preserve signed Net CapEx when grants > gross CapEx & catch sign flips!)
      const grossCapex = get("GROSS_CAPEX");
      const chipsGrants = get("CHIPS_GRANTS");
      const netCapex = get("NET_CAPEX");
      if (grossCapex.value !== undefined && chipsGrants.value !== undefined && netCapex.value !== undefined && !grossCapex.err && !chipsGrants.err && !netCapex.err) {
        hasFoundrySignals = true;
        const grantsMag = Math.abs(chipsGrants.value);
        const expectedSigned = grossCapex.value < 0 ? grossCapex.value + grantsMag : grossCapex.value - grantsMag;
        const actualSigned = netCapex.value;
        const variance = actualSigned - expectedSigned;
        const tol = moneyTol(Math.max(Math.abs(grossCapex.value), grantsMag), netCapex.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_NET_CAPEX_PROOF",
          label: `CHIPS Act Net CapEx Proof (${period})`,
          expected: expectedSigned,
          actual: actualSigned,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Gross CapEx (${formatSemiMoney(grossCapex.value, sheetCcy)}) ${grossCapex.value < 0 ? "+" : "−"} CHIPS / Gov Grants (${formatSemiMoney(grantsMag, sheetCcy)}) = ${formatSemiMoney(expectedSigned, sheetCcy)} vs reported Net CapEx ${formatSemiMoney(actualSigned, sheetCcy)}.`,
          refs: dedupRefs([grossCapex.ref!, chipsGrants.ref!, netCapex.ref!]),
        });
      }

      // 8. CapEx Intensity Proof: CapEx / Total Revenue (uses Gross CapEx unless Net CapEx is the only one or matches)
      const capexInt = get("CAPEX_INTENSITY");
      const capexSlot = grossCapex.value !== undefined ? grossCapex : netCapex;
      const capexBlocked = grossCapex.err !== undefined || (grossCapex.value === undefined && netCapex.err !== undefined);
      if (capexInt.value !== undefined && capexSlot.value !== undefined && totRev.value !== undefined && totRev.value > 0 && !capexInt.err && !totRev.err && !capexBlocked) {
        const capMag = Math.abs(capexSlot.value);
        let expInt = capMag / totRev.value;
        let usedSlot = capexSlot;
        // If both Gross and Net CapEx exist and Net CapEx ties to reported intensity while Gross doesn't, respect Net CapEx!
        if (grossCapex.value !== undefined && netCapex.value !== undefined && !netCapex.err) {
          const netInt = Math.abs(netCapex.value) / totRev.value;
          if (Math.abs(capexInt.value - netInt) < Math.abs(capexInt.value - expInt) && Math.abs(capexInt.value - netInt) <= pctTol(netInt)) {
            expInt = netInt;
            usedSlot = netCapex;
          }
        }
        const variance = capexInt.value - expInt;
        const tol = pctTol(expInt);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_CAPEX_INTENSITY_PROOF",
          label: `CapEx Intensity Proof (${period})`,
          expected: expInt,
          actual: capexInt.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `CapEx (${formatSemiMoney(Math.abs(usedSlot.value!), sheetCcy)}) / Total Revenue (${formatSemiMoney(totRev.value, sheetCcy)}) = ${fmtPct(expInt)} vs reported ${fmtPct(capexInt.value)}.`,
          refs: dedupRefs([usedSlot.ref!, totRev.ref!, capexInt.ref!]),
        });
      }

      // 9. Semiconductor Inventory Days (DIO) Proof: (Inventory / Annualized COGS) * Calendar Days (365/366)
      const inv = get("INVENTORY");
      const dio = get("DIO_DAYS");
      if (inv.value !== undefined && cogs.value !== undefined && Math.abs(cogs.value) > 0 && dio.value !== undefined && !inv.err && !cogs.err && !dio.err) {
        const annCogs = Math.abs(cogs.value) * annFactor;
        const expDio = (inv.value / annCogs) * calDays;
        const variance = dio.value - expDio;
        const tol = Math.max(1.5, 0.015 * expDio);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_DIO_PROOF",
          label: `Semiconductor Inventory Days (DIO) Proof (${period})`,
          expected: expDio,
          actual: dio.value,
          variance,
          unit: "DAYS",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Inventory (${formatSemiMoney(inv.value, sheetCcy)}) / Annualized COGS (${formatSemiMoney(annCogs, sheetCcy)}) × ${calDays}d = ${expDio.toFixed(1)} days vs reported ${dio.value.toFixed(1)} days.`,
          refs: dedupRefs([inv.ref!, cogs.ref!, dio.ref!]),
        });
      }

      // 10. AI Data Center PUE Proof: Total Facility Power (MW) / Critical IT Load (MW) = PUE
      const facMw = get("TOTAL_FACILITY_POWER_MW");
      const itMw = get("CRITICAL_IT_LOAD_MW");
      const leasedMw = get("LEASED_POWER_MW");
      const pue = get("PUE");
      if (facMw.value !== undefined && itMw.value !== undefined && itMw.value > 0 && pue.value !== undefined && !facMw.err && !itMw.err && !pue.err) {
        hasAiDcSignals = true;
        const expPue = facMw.value / itMw.value;
        const variance = pue.value - expPue;
        const tol = Math.max(0.015, 0.005 * expPue);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AI_DC_PUE_PROOF",
          label: `AI Data Center PUE Proof (${period})`,
          expected: expPue,
          actual: pue.value,
          variance,
          unit: "RATIO",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Total Facility Power (${facMw.value.toFixed(2)} MW) / Critical IT Load (${itMw.value.toFixed(2)} MW) = ${expPue.toFixed(2)} vs reported PUE ${pue.value.toFixed(2)}.`,
          refs: dedupRefs([facMw.ref!, itMw.ref!, pue.ref!]),
        });
      }

      // 11. AI Cluster Rack Density Proof: (Critical IT Load MW * 1,000 kW/MW) / Deployed Racks = kW/Rack
      const racks = get("DEPLOYED_RACKS");
      const rackDensity = get("RACK_DENSITY_KW");
      if (itMw.value !== undefined && racks.value !== undefined && racks.value > 0 && rackDensity.value !== undefined && !itMw.err && !racks.err && !rackDensity.err) {
        hasAiDcSignals = true;
        const expKwRack = (itMw.value * 1000) / racks.value;
        const variance = rackDensity.value - expKwRack;
        const tol = Math.max(0.25, 0.01 * expKwRack);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AI_DC_RACK_DENSITY_PROOF",
          label: `AI Rack Power Density Proof (${period})`,
          expected: expKwRack,
          actual: rackDensity.value,
          variance,
          unit: "KW_RACK",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Critical IT Load (${(itMw.value * 1000).toLocaleString("en-US")} kW) / Deployed Racks (${racks.value.toLocaleString("en-US")}) = ${expKwRack.toFixed(2)} kW/Rack vs reported ${rackDensity.value.toFixed(2)} kW/Rack.`,
          refs: dedupRefs([itMw.ref!, racks.ref!, rackDensity.ref!]),
        });
      }

      // 12. AI Data Center Revenue per MW-yr & $/kW-month Proofs
      const dcRev = get("DC_REVENUE");
      const revPerMw = get("REV_PER_MW_YR");
      const revPerKwMo = get("REV_PER_KW_MO");
      const dcRevBlocked = dcRev.err !== undefined || (dcRev.value === undefined && totRev.err !== undefined);
      const effDcRev = dcRev.value !== undefined ? dcRev : totRev;
      const effMwBlocked = leasedMw.err !== undefined || (leasedMw.value === undefined && itMw.err !== undefined);
      const effMw = leasedMw.value !== undefined ? leasedMw : itMw;

      if (revPerMw.value !== undefined && effDcRev.value !== undefined && effMw.value !== undefined && effMw.value > 0 && !revPerMw.err && !dcRevBlocked && !effMwBlocked) {
        hasAiDcSignals = true;
        const annDcRev = effDcRev.value * annFactor;
        const expRevMw = annDcRev / effMw.value;
        const variance = revPerMw.value - expRevMw;
        const tol = Math.max(0.015 * revPerMw.localScale, 0.01 * expRevMw);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AI_DC_REV_PER_MW_PROOF",
          label: `AI Data Center Revenue per MW Proof (${period})`,
          expected: expRevMw,
          actual: revPerMw.value,
          variance,
          unit: "PRICE_MW",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Annualized Data Center Revenue (${formatSemiMoney(annDcRev, sheetCcy)}) / Power (${effMw.value.toFixed(2)} MW) = ${formatSemiMoney(expRevMw, sheetCcy)}/MW-yr vs reported ${formatSemiMoney(revPerMw.value, sheetCcy)}/MW-yr.`,
          refs: dedupRefs([effDcRev.ref!, effMw.ref!, revPerMw.ref!]),
        });
      }

      if (revPerKwMo.value !== undefined && effDcRev.value !== undefined && effMw.value !== undefined && effMw.value > 0 && !revPerKwMo.err && !dcRevBlocked && !effMwBlocked) {
        hasAiDcSignals = true;
        const annDcRev = effDcRev.value * annFactor;
        const expKwMo = annDcRev / (effMw.value * 1000 * 12);
        const variance = revPerKwMo.value - expKwMo;
        const tol = Math.max(0.5, 0.01 * expKwMo);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AI_DC_REV_PER_KW_MO_PROOF",
          label: `AI Data Center Pricing ($/kW-Month) Proof (${period})`,
          expected: expKwMo,
          actual: revPerKwMo.value,
          variance,
          unit: "PRICE_KW_MO",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Annualized Data Center Revenue (${formatSemiMoney(annDcRev, sheetCcy)}) / (${(effMw.value * 1000).toLocaleString("en-US")} kW × 12 mos) = ${formatSemiMoney(expKwMo, sheetCcy)}/kW-mo vs reported ${formatSemiMoney(revPerKwMo.value, sheetCcy)}/kW-mo.`,
          refs: dedupRefs([effDcRev.ref!, effMw.ref!, revPerKwMo.ref!]),
        });
      }

      // 13. AI GPU Cluster IT Load Proof: (GPU Count * kW/GPU) / 1,000 = GPU IT Load (MW)
      const gpus = get("GPU_COUNT");
      const kwPerGpu = get("POWER_PER_GPU_KW");
      const gpuItMw = get("GPU_IT_LOAD_MW");
      if (gpus.value !== undefined && kwPerGpu.value !== undefined && gpuItMw.value !== undefined && !gpus.err && !kwPerGpu.err && !gpuItMw.err) {
        hasAiDcSignals = true;
        const expGpuMw = (gpus.value * kwPerGpu.value) / 1000;
        const variance = gpuItMw.value - expGpuMw;
        const tol = Math.max(0.05, 0.01 * expGpuMw);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AI_GPU_CLUSTER_POWER_PROOF",
          label: `AI GPU Cluster IT Power Proof (${period})`,
          expected: expGpuMw,
          actual: gpuItMw.value,
          variance,
          unit: "MW",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `${gpus.value.toLocaleString("en-US")} GPUs × ${kwPerGpu.value.toFixed(2)} kW/GPU = ${expGpuMw.toFixed(2)} MW vs reported ${gpuItMw.value.toFixed(2)} MW.`,
          refs: dedupRefs([gpus.ref!, kwPerGpu.ref!, gpuItMw.ref!]),
        });
      }

      // Implied values for watches
      const impliedBtb =
        btb.value !== undefined
          ? btb.value
          : bookings.value !== undefined && btbDenom.value !== undefined && btbDenom.value > 0 && !bookings.err && !btbDenomBlocked
            ? bookings.value / btbDenom.value
            : undefined;
      const impliedFabUtil =
        fabUtil.value !== undefined
          ? fabUtil.value
          : wShip.value !== undefined && wCap.value !== undefined && wCap.value > 0 && !wShip.err && !wCap.err
            ? wShip.value / wCap.value
            : undefined;
      const impliedDio =
        dio.value !== undefined
          ? dio.value
          : inv.value !== undefined && cogs.value !== undefined && Math.abs(cogs.value) > 0 && !inv.err && !cogs.err
            ? (inv.value / (Math.abs(cogs.value) * annFactor)) * calDays
            : undefined;
      const impliedPue =
        pue.value !== undefined
          ? pue.value
          : facMw.value !== undefined && itMw.value !== undefined && itMw.value > 0 && !facMw.err && !itMw.err
            ? facMw.value / itMw.value
            : undefined;
      const impliedYield =
        wYield.value !== undefined
          ? wYield.value
          : goodDies.value !== undefined && grossDies.value !== undefined && grossDies.value > 0 && !goodDies.err && !grossDies.err
            ? goodDies.value / grossDies.value
            : undefined;

      // 5 Independent AMBER Semiconductor & AI Infrastructure Risk Watches (RT60-05 & RT60-13!)
      if (impliedBtb !== undefined && impliedBtb < 0.95) {
        hasFoundrySignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_BOOK_TO_BILL_WATCH",
          label: `Semiconductor Down-Cycle Book-to-Bill Watch (${period})`,
          expected: ">= 0.95x",
          actual: impliedBtb,
          variance: impliedBtb - 0.95,
          unit: "RATIO",
          status: "WARNING",
          detail: `Book-to-Bill ratio is ${impliedBtb.toFixed(2)}x (< 0.95x threshold) — order contraction / semiconductor cycle deceleration risk.`,
          refs: dedupRefs([bookings.ref, btbDenom.ref, btb.ref].filter((r): r is SemiCellRef => Boolean(r))),
        });
      }
      if (impliedFabUtil !== undefined && impliedFabUtil < 0.7) {
        hasFoundrySignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_FAB_UTIL_WATCH",
          label: `Under-Utilized Fab Overhead Margin Watch (${period})`,
          expected: ">= 70.00%",
          actual: impliedFabUtil,
          variance: impliedFabUtil - 0.7,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Fab utilization is ${fmtPct(impliedFabUtil)} (< 70% threshold) — high fixed depreciation overhead under-absorption risk.`,
          refs: dedupRefs([wShip.ref, wCap.ref, fabUtil.ref].filter((r): r is SemiCellRef => Boolean(r))),
        });
      }
      if (impliedDio !== undefined && impliedDio > 120) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_DIO_WATCH",
          label: `Semiconductor Channel Inventory Glut Watch (${period})`,
          expected: "<= 120.0 days",
          actual: impliedDio,
          variance: impliedDio - 120,
          unit: "DAYS",
          status: "WARNING",
          detail: `Inventory Days (DIO) reached ${impliedDio.toFixed(1)} days (> 120 days threshold) — inspect ASC 330 LCNRV write-down and channel inventory buildup.`,
          refs: dedupRefs([inv.ref, cogs.ref, dio.ref].filter((r): r is SemiCellRef => Boolean(r))),
        });
      }
      if (impliedPue !== undefined && impliedPue > 1.5) {
        hasAiDcSignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AI_DC_PUE_WATCH",
          label: `AI Data Center Power Efficiency (PUE) Watch (${period})`,
          expected: "<= 1.50",
          actual: impliedPue,
          variance: impliedPue - 1.5,
          unit: "RATIO",
          status: "WARNING",
          detail: `Data center PUE is ${impliedPue.toFixed(2)} (> 1.50 hyperscale AI threshold) — cooling overhead reduces billable IT MW capacity.`,
          refs: dedupRefs([facMw.ref, itMw.ref, pue.ref].filter((r): r is SemiCellRef => Boolean(r))),
        });
      }
      // RT60-05: Independent Wafer Yield watch (NEVER swallowed by PUE watch & distinct accountKey!)
      if (impliedYield !== undefined && impliedYield < 0.7) {
        hasFoundrySignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "SEMI_WAFER_YIELD_WATCH",
          label: `Leading-Node Wafer Yield Ramp Watch (${period})`,
          expected: ">= 70.00%",
          actual: impliedYield,
          variance: impliedYield - 0.7,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Wafer yield is ${fmtPct(impliedYield)} (< 70% commercial ramp threshold) — elevated scrap cost & gross margin pressure.`,
          refs: dedupRefs([goodDies.ref, grossDies.ref, wYield.ref].filter((r): r is SemiCellRef => Boolean(r))),
        });
      }

      const periodMoneyTol = moneyTol(
        Math.max(totRev.value ?? 0, wRev.value ?? 0, dcRev.value ?? 0, grossCapex.value ?? 0, 1),
        sheetMoneyScale,
      );

      schedule.push({
        sheet: sheet.name,
        period,
        periodColIdx: pc.colIdx,
        currency: sheetCcy,
        annualizationFactor: annFactor,
        calendarDays: calDays,
        moneyTol: periodMoneyTol,
        waferShipments: wShip.value,
        waferCapacity: wCap.value,
        fabUtilizationPct: impliedFabUtil,
        waferAsp: wAsp.value,
        waferRevenue: wRev.value,
        grossDies: grossDies.value,
        goodDies: goodDies.value,
        waferYieldPct: impliedYield,
        netBookings: bookings.value,
        billings: billings.value,
        bookToBill: impliedBtb,
        orderBacklog: backlog.value,
        backlogCoverageYears:
          backlogCov.value !== undefined
            ? backlogCov.backlogUnit === "QUARTERS"
              ? backlogCov.value / 4
              : backlogCov.value
            : undefined,
        totalRevenue: totRev.value,
        cogs: cogs.value !== undefined ? Math.abs(cogs.value) : undefined,
        grossMarginPct: gm.value,
        grossCapex: grossCapex.value !== undefined ? Math.abs(grossCapex.value) : undefined,
        chipsGrants: chipsGrants.value !== undefined ? Math.abs(chipsGrants.value) : undefined,
        netCapex: netCapex.value,
        capexIntensityPct: capexInt.value,
        inventory: inv.value,
        dioDays: impliedDio,
        totalFacilityPowerMw: facMw.value,
        criticalItLoadMw: itMw.value,
        leasedPowerMw: leasedMw.value,
        pue: impliedPue,
        deployedRacks: racks.value,
        rackDensityKw: rackDensity.value,
        dcRevenue: dcRev.value,
        revPerMwYr: revPerMw.value,
        revPerKwMo: revPerKwMo.value,
        gpuCount: gpus.value,
        powerPerGpuKw: kwPerGpu.value,
        gpuItLoadMw: gpuItMw.value,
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
  const latestWithCcy = <T>(getter: (s: SemiPeriodSchedule) => T | undefined): { value?: T; currency?: string } => {
    for (let i = orderedSched.length - 1; i >= 0; i--) {
      const s = orderedSched[i]!;
      const v = getter(s);
      if (v !== undefined) return { value: v, currency: s.currency };
    }
    return {};
  };

  const standardLabel =
    hasFoundrySignals && hasAiDcSignals
      ? "SEMI / ASHRAE Foundry, Semiconductor & AI Data Center Infrastructure"
      : hasAiDcSignals
        ? "ASHRAE / Hyperscale AI Data Center & GPU Cluster Economics"
        : "SEMI / WSTS Semiconductor, Foundry & Fab Equipment Economics";

  const latestRev = latestWithCcy((s) => s.totalRevenue ?? s.waferRevenue ?? s.dcRevenue);
  const latestAsp = latestWithCcy((s) => s.waferAsp);

  const metrics: SemiAuditMetrics = {
    standardLabel,
    periodCount: schedule.length,
    latestPeriod: orderedSched[orderedSched.length - 1]?.period,
    latestTotalRevenue: latestRev.value,
    latestTotalRevenueCurrency: latestRev.currency,
    latestWaferAsp: latestAsp.value,
    latestWaferAspCurrency: latestAsp.currency,
    latestFabUtilizationPct: latestWithCcy((s) => s.fabUtilizationPct).value,
    latestWaferYieldPct: latestWithCcy((s) => s.waferYieldPct).value,
    latestBookToBill: latestWithCcy((s) => s.bookToBill).value,
    latestGrossMarginPct: latestWithCcy((s) => s.grossMarginPct).value,
    latestCapexIntensityPct: latestWithCcy((s) => s.capexIntensityPct).value,
    latestDioDays: latestWithCcy((s) => s.dioDays).value,
    latestPue: latestWithCcy((s) => s.pue).value,
    latestRackDensityKw: latestWithCcy((s) => s.rackDensityKw).value,
    latestCriticalItLoadMw: latestWithCcy((s) => s.criticalItLoadMw).value,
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

export function buildSemiconductorAiInfraAuditMemoMarkdown(
  report: SemiAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Semiconductor, Foundry & AI Data Center Infrastructure Audit Memo");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / Entity:** ${mdCell(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Engagement Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Source:** \`${mdCell(report.sourceName)}\``);
  lines.push(`- **Standard:** ${mdCell(report.metrics.standardLabel)}`);
  lines.push(
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  );
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestTotalRevenue !== undefined) {
    lines.push(
      `- **Latest Revenue:** ${formatSemiMoney(report.metrics.latestTotalRevenue, report.metrics.latestTotalRevenueCurrency ?? report.currency)}${report.metrics.latestPeriod ? ` (${mdCell(report.metrics.latestPeriod)})` : ""}`,
    );
  }
  if (report.metrics.latestFabUtilizationPct !== undefined) {
    lines.push(`- **Fab Utilization:** ${fmtPct(report.metrics.latestFabUtilizationPct)}`);
  }
  if (report.metrics.latestWaferAsp !== undefined) {
    lines.push(`- **Wafer ASP:** ${formatSemiMoney(report.metrics.latestWaferAsp, report.metrics.latestWaferAspCurrency ?? report.currency)}/wafer`);
  }
  if (report.metrics.latestBookToBill !== undefined) {
    lines.push(`- **Book-to-Bill Ratio:** ${report.metrics.latestBookToBill.toFixed(2)}x`);
  }
  if (report.metrics.latestDioDays !== undefined) {
    lines.push(`- **Inventory Days (DIO):** ${report.metrics.latestDioDays.toFixed(1)} days`);
  }
  if (report.metrics.latestPue !== undefined) {
    lines.push(`- **AI Data Center PUE:** ${report.metrics.latestPue.toFixed(2)}`);
  }
  if (report.metrics.latestRackDensityKw !== undefined) {
    lines.push(`- **AI Rack Density:** ${report.metrics.latestRackDensityKw.toFixed(1)} kW/Rack`);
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
  const fmtVal = (v: number | string, u: SemiAuditCheck["unit"], ccy: string): string => {
    if (typeof v === "string") return mdCell(v);
    if (u === "CURRENCY") return formatSemiMoney(v, ccy);
    if (u === "PERCENT") return fmtPct(v);
    if (u === "RATIO") return `${v.toFixed(2)}x`;
    if (u === "DAYS") return `${v.toFixed(1)}d`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    if (u === "QUARTERS") return `${v.toFixed(2)} qtrs`;
    if (u === "KW_RACK") return `${v.toFixed(1)} kW/Rack`;
    if (u === "MW") return `${v.toFixed(2)} MW`;
    if (u === "PRICE_MW") return `${formatSemiMoney(v, ccy)}/MW-yr`;
    if (u === "PRICE_KW_MO") return `${formatSemiMoney(v, ccy)}/kW-mo`;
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
