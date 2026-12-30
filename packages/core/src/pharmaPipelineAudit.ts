/**
 * Crossfoot v6.9.0 — Commercial Engine #47:
 * Institutional Pharma, Biotech & MedTech R&D Pipeline, rNPV, Gross-to-Net (GTN) Revenue Bridge,
 * Royalty & Patent Cliff Economics Audit Engine (ASC 730 / ASC 606 / IAS 38 / FDA-EMA Clinical PoS).
 *
 * Hardened against Round 59 Independent Staff Red-Team Audit (RT59-01 .. RT59-20):
 *  - RT59-01: Exact money scale detection for ($M)/($B)/($K)/(M)/($ in actual)/(SEK M)/(BRL M)
 *  - RT59-02: Accumulates multi-row additive GTN deductions (Medicaid + Medicare + Commercial PBM rebates, Co-Pay + 340B + Returns)
 *  - RT59-03: Sign-preserving GTN convention inference so favorable prior-period GTN true-ups reduce deductions accurately
 *  - RT59-04: eNPV classified as PIPELINE_RNPV (expected/probability-weighted NPV), never double-risk-adjusted
 *  - RT59-05: Burn periodicity ("Annualized" -> 1x, "Quarterly" -> 4x) & cash-flow inflow sign guard
 *  - RT59-06: Combined clinical phases (Phase I/II, Phase II/III, Phase 1b/2a) & phase-qualified LOA disambiguation
 *  - RT59-07: Zero-fallback Net Product Sales error blocking on Gross Margin & Patent Cliff proofs
 *  - RT59-08: Strict non-pharma rejection (Retail/CPG, Semiconductor/IP Licensing, Mining/Gold Royalties, Franchise/Media)
 *  - RT59-09: Cash Runway (Quarters) + "8 quarters" unit support
 *  - RT59-10: SEK/NOK/DKK priority before kr., NZ$/MX$ before $, kr./Fr. & currency-before-parens parsing ("C$(100)", "DKK (100)")
 *  - RT59-11: Compact 4-digit & prefix headers (1Q25, 1Q2025, 1H25, 1H2025, 9M25, 9M2025, FY2025Q1)
 *  - RT59-14: Strict mdCell() escaping (newlines, \, |, <, >) in memo markdown
 *  - RT59-15: Whole-percent 1 disambiguation & raised early-biotech R&D intensity ceiling (10,000%)
 *  - RT59-16: Best-fit header row selection (prefers >=2 period cols over stray metadata cell)
 *  - RT59-17: Per-check currency, per-metric latest*Currency & shared formatPharmaMoney() helper
 *  - RT59-18: Clinical-stage pre-revenue R&D > 75% of burn watch + "R&D Cost (PV)" / "Unrisked R&D Cost"
 *  - RT59-19: latestTotalRevenue included in memo summary
 */

import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface PharmaCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface PharmaAuditCheck {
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
  unit: "CURRENCY" | "PERCENT" | "YEARS" | "MONTHS" | "QUARTERS" | "TEXT";
  status: "PASS" | "WARNING" | "FAIL";
  detail: string;
  refs: PharmaCellRef[];
}

export interface PharmaPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  annualizationFactor: number;
  burnAnnualizationFactor: number;
  moneyTol: number;
  grossProductSales?: number;
  gtnRebates?: number;
  gtnChargebacks?: number;
  gtnDiscountsOther?: number;
  totalGtnDeductions?: number;
  netProductSales?: number;
  gtnDiscountRatePct?: number;
  collaborationRevenue?: number;
  royaltyRevenue?: number;
  totalRevenue?: number;
  partnerNetSales?: number;
  royaltyRatePct?: number;
  cogs?: number;
  grossMarginPct?: number;
  rdExpense?: number;
  rdIntensityPct?: number;
  phase1PosPct?: number;
  phase12PosPct?: number;
  phase2PosPct?: number;
  phase23PosPct?: number;
  phase3PosPct?: number;
  approvalPosPct?: number;
  cumulativePosPct?: number;
  unadjustedPeakSales?: number;
  riskAdjustedPeakSales?: number;
  unriskedNpv?: number;
  riskAdjustedRdCost?: number;
  pipelineRnpv?: number;
  loeRevenue?: number;
  patentCliffExposurePct?: number;
  cashAndEquivalents?: number;
  marketableSecurities?: number;
  totalCashLiquidity?: number;
  operatingCashBurn?: number;
  cashRunwayYears?: number;
  cashRunwayUnit?: "YEARS" | "MONTHS" | "QUARTERS";
}

export interface PharmaAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestNetProductSales?: number;
  latestNetProductSalesCurrency?: string;
  latestTotalRevenue?: number;
  latestTotalRevenueCurrency?: string;
  latestGtnDiscountRatePct?: number;
  latestRdIntensityPct?: number;
  latestCumulativePosPct?: number;
  latestPipelineRnpv?: number;
  latestPipelineRnpvCurrency?: string;
  latestPatentCliffExposurePct?: number;
  latestCashRunwayYears?: number;
}

export interface PharmaAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  currency: string;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: PharmaAuditMetrics;
  schedule: PharmaPeriodSchedule[];
  checks: PharmaAuditCheck[];
  warnings: string[];
}

export interface PharmaAuditOptions {
  materiality?: number;
  currency?: string;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/;

/** Shared canonical currency formatter used by Core, Exporter, and Web UI (RT59-17). */
export function formatPharmaMoney(v: number, ccy = "USD"): string {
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
  const isZeroDec = code === "JPY" || code === "KRW";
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

/** RT59-10: Check explicit Nordic ISO codes (SEK/NOK/DKK) BEFORE ambiguous kr., and NZ$/MX$ BEFORE $! */
function inferCurrencyFromText(text: string): string | undefined {
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bDKK\b/i.test(text)) return "DKK";
  if (/\bCHF\b|\bSFr\.?(?:\s|$|\d)/i.test(text) || /(?:^|[\s(])Fr\.?(?:\s|\d)/i.test(text)) return "CHF";
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bNZD\b|NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|MX\$/i.test(text)) return "MXN";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(text)) return "AUD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(text)) return "BRL";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bKRW\b|₩/.test(text)) return "KRW";
  if (/\bCNY\b|\bRMB\b/i.test(text)) return "CNY";
  if (/\bSGD\b|(?<![A-Za-z])S\$/i.test(text)) return "SGD";
  if (/\bHKD\b|HK\$/i.test(text)) return "HKD";
  if (/\bUSD\b|US\$|\$/i.test(text)) return "USD";
  if (/\bkr\.?(?:\s|$|\d|\))/i.test(text)) return "DKK";
  return undefined;
}

const CCY_TOKEN_RE = "(?:(?:US|HK|NZ|MX|C|A|R|S)\\$|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|JPY|INR|KRW|CNY|RMB|SGD|HKD|NZD|MXN|kr\\.?|S?Fr\\.?)";

/** RT59-01: No outer `\b` before `(` or currency symbols; supports ($M), ($B), ($K), ($ in actual), (SEK M), (BRL M). */
function inferMoneyScaleFromText(text: string): number | undefined {
  if (
    new RegExp(`\\(\\s*(?:${CCY_TOKEN_RE}\\s*)?(?:in\\s+)?(?:actual|exact|unscaled|ones)\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOKEN_RE}\\s+in\\s+(?:actual|exact|unscaled|ones)\\b`, "i").test(text)
  ) {
    return 1;
  }
  if (
    /\bin\s+billions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOKEN_RE}\\s*(?:in\\s+)?billions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOKEN_RE}\\s*)?(?:billions?|B)\\s*\\)`, "i").test(text) ||
    new RegExp(`\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|JPY|INR|KRW|CNY|RMB|SGD|HKD)\\s+B\\b`, "i").test(text)
  ) {
    return 1e9;
  }
  if (
    /\bin\s+millions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOKEN_RE}\\s*(?:in\\s+)?millions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOKEN_RE}\\s*)?(?:millions?|M|MM)\\s*\\)`, "i").test(text) ||
    new RegExp(`\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|JPY|INR|KRW|CNY|RMB|SGD|HKD)\\s+M\\b`, "i").test(text)
  ) {
    return 1e6;
  }
  if (
    /\bin\s+thousands?\b|\b000s?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOKEN_RE}\\s*(?:in\\s+)?thousands?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOKEN_RE}\\s*)?(?:thousands?|K)\\s*\\)`, "i").test(text) ||
    new RegExp(`\\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|JPY|INR|KRW|CNY|RMB|SGD|HKD)\\s+K\\b`, "i").test(text)
  ) {
    return 1e3;
  }
  return undefined;
}

/** RT59-09 & RT59-10: Parse quarters, kr./Fr., and currency-before-parens ("C$(100)", "$(100)", "DKK (100)"). */
function parseNumericWithCurrency(
  cell: XlsxCellModel | undefined,
  opts: { isPercent?: boolean; isDuration?: boolean } = {},
): {
  value: number | undefined;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  inlineUnit?: "YEARS" | "MONTHS" | "QUARTERS";
  hasInlineSuffix?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) {
    return { value: eff };
  }
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^[-–—]+$/.test(s) || /^(?:n\/?a|nm|n\/?m|nil|none)$/i.test(s)) return { value: undefined };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    let inlineUnit: "YEARS" | "MONTHS" | "QUARTERS" | undefined;
    if (opts.isDuration) {
      if (/\b(?:quarters?|qtrs?\.?)\b/i.test(s)) inlineUnit = "QUARTERS";
      else if (/\b(?:months?|mos?\.?)\b/i.test(s)) inlineUnit = "MONTHS";
      else if (/\b(?:years?|yrs?\.?)\b/i.test(s)) inlineUnit = "YEARS";
    }
    // RT59-10: Strip currency tokens BEFORE checking accounting parentheses so "C$(100)" & "DKK (100)" parse cleanly!
    s = s
      .replace(/\b(?:USD|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|BRL|JPY|INR|KRW|CNY|RMB|SGD|HKD|NZD|MXN)\b/gi, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/\b(?:S?Fr|kr)\.?(?=\s|\d|\(|$)/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/\b(?:years?|yrs?\.?|months?|mos?\.?|quarters?|qtrs?\.?|x)\b/gi, "")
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
    return { value: v, explicitCcy, hadPercentSign, inlineUnit, hasInlineSuffix };
  }
  return { value: undefined };
}

/** RT59-15: Support sibling whole-percent convention so unformatted `1` = `1%` when peers are whole-percent. */
function normalizeRateValue(
  raw: number,
  cell: XlsxCellModel | undefined,
  hadPercentSign?: boolean,
  maxWholePct = 100,
  sheetUsesWholePct = false,
): number {
  if (hadPercentSign) return raw;
  const nf = (cell?.numFmt ?? "").toLowerCase();
  if (cell?.isPercentFmt || nf.includes("%")) return raw;
  if (Math.abs(raw) > 1.0 && Math.abs(raw) <= maxWholePct) return raw / 100;
  if (sheetUsesWholePct && Math.abs(raw) === 1.0) return raw / 100;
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
  if (/^(?:Base\s+Case|Risk-?Adjusted|Pipeline\s+Summary|Current|Actuals?|Projected|Estimate|Phase\s+(?:I|II|III|1|2|3)|Program\s+[A-Z0-9-]+)$/i.test(t)) {
    return true;
  }
  return false;
}

/** RT59-11: Support 1Q25, 1Q2025, 1H25, 1H2025, 9M25, 9M2025, FY2025Q1, FY25Q1! */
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

/** RT59-11: Accurate chronological sorting for compact 2-digit and 4-digit quarter/half/9M headers! */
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
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q4|4Q|H2|2H|FY|12M)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|\bDecember\b)/i.test(period)
  ) {
    sub = 12;
  }
  return yr * 100 + sub + idx * 0.001;
}

type PharmaKey =
  | "GROSS_PRODUCT_SALES"
  | "GTN_REBATES"
  | "GTN_CHARGEBACKS"
  | "GTN_DISCOUNTS_OTHER"
  | "TOTAL_GTN_DEDUCTIONS"
  | "NET_PRODUCT_SALES"
  | "GTN_DISCOUNT_RATE"
  | "COLLAB_REVENUE"
  | "ROYALTY_REVENUE"
  | "TOTAL_REVENUE"
  | "PARTNER_NET_SALES"
  | "ROYALTY_RATE"
  | "COGS"
  | "GROSS_MARGIN"
  | "RD_EXPENSE"
  | "RD_INTENSITY"
  | "PHASE1_POS"
  | "PHASE1_2_POS"
  | "PHASE2_POS"
  | "PHASE2_3_POS"
  | "PHASE3_POS"
  | "APPROVAL_POS"
  | "CUMULATIVE_POS"
  | "UNADJ_PEAK_SALES"
  | "RISK_ADJ_PEAK_SALES"
  | "UNRISKED_NPV"
  | "RISK_ADJ_RD_COST"
  | "PIPELINE_RNPV"
  | "LOE_REVENUE"
  | "PATENT_CLIFF_EXPOSURE"
  | "CASH_EQUIV"
  | "MARKETABLE_SEC"
  | "TOTAL_CASH_LIQUIDITY"
  | "OPERATING_CASH_BURN"
  | "CASH_RUNWAY";

interface ClassifiedPharmaRow {
  key: PharmaKey;
  priority: number;
  runwayUnit?: "YEARS" | "MONTHS" | "QUARTERS";
  burnPeriodicity?: "ANNUAL" | "QUARTERLY" | "PERIOD";
  isCashFlowSign?: boolean;
  isSubTotal?: boolean;
}

function classifyPharmaRow(labelRaw: string): ClassifiedPharmaRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;
  const lClean = l
    .replace(
      /\(\s*(?:(?:(?:US|HK|NZ|MX|C|A|R|S)\$|[$€£¥₹₩]|USD|EUR|GBP|CHF|DKK|SEK|NOK|CAD|AUD|JPY|KRW|CNY|RMB|INR|BRL|SGD|HKD|NZD|MXN)\s*(?:in\s+(?:billions?|millions?|thousands?|actual)|[BMK])?|in\s+(?:billions?|millions?|thousands?|actual|dollars?|euros?|pounds?|kroner|francs)|000s?|actual|exact|unscaled|%|years?|yrs?\.?|months?|mos?\.?|quarters?|qtrs?\.?|pv)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  if (/\b(?:guidance|consensus|budget|forecast\s+range|benchmark|target\s+range|note\s+\d|yoy\s+change|bps|basis\s+points?|variance|delta\s+vs)\b/i.test(l)) {
    return null;
  }

  const isTotal = /\b(?:total|consolidated|combined|global|worldwide|enterprise)\b/i.test(l);
  const isSegment = /\b(?:us\s+only|ex-?us|international\s+only|oncology\s+only|immunology\s+only|vaccines?\s+only|rare\s+disease\s+only)\b/i.test(l);
  const prio = isTotal && !isSegment ? 3 : isSegment ? 1 : 2;

  // 1. Gross-to-Net (GTN) Revenue Bridge
  if (/\b(?:gross\s+product\s+(?:sales|revenues?)|gross\s+pharma(?:ceutical)?\s+(?:sales|revenues?)|gross\s+prescription\s+(?:sales|revenues?)|gross\s+drug\s+sales)\b/i.test(lClean) && !/\b(?:margin|%|profit|to[- ]net|deduction|discount|rate)\b/i.test(l)) {
    return { key: "GROSS_PRODUCT_SALES", priority: prio };
  }
  if (/\b(?:gross[- ]to[- ]net|gtn)\s*(?:discount|deduction|allowance|adjustment)?\s*(?:rate|%|percentage)\b/i.test(lClean) || (/\b(?:gross[- ]to[- ]net|gtn)\b/i.test(lClean) && /%|\brate\b/i.test(l))) {
    return { key: "GTN_DISCOUNT_RATE", priority: prio };
  }
  if (/\b(?:total\s+)?(?:gross[- ]to[- ]net|gtn)\s+(?:deductions?|adjustments?|discounts?|allowances?|provisions?|rebates?\s+and\s+discounts?)\b/i.test(lClean) && !/%|\brate\b/i.test(l) && !/\b(?:other|prior[- ]period)\b/i.test(l)) {
    return { key: "TOTAL_GTN_DEDUCTIONS", priority: prio };
  }
  if (/\b(?:medicaid|medicare(?:\s+part\s+[bd])?|pbm|commercial|government|managed\s+care|tricare)?\s*(?:rebates?(?:\s+and\s+discounts?)?|sales\s+rebates?)\b/i.test(lClean) && !/\b(?:%|rate|gross[- ]to[- ]net|gtn|chargeback)\b/i.test(l)) {
    return { key: "GTN_REBATES", priority: prio, isSubTotal: /\btotal\s+rebates?\b/i.test(lClean) };
  }
  if (/\b(?:wholesaler\s+|government\s+|340b\s+)?chargebacks?\b/i.test(lClean) && !/\b(?:%|rate)\b/i.test(l)) {
    return { key: "GTN_CHARGEBACKS", priority: prio, isSubTotal: /\btotal\s+chargebacks?\b/i.test(lClean) };
  }
  if (/\b(?:co-?pay(?:\s+assistance)?|patient\s+assistance|340b\s+discounts?|product\s+returns?(?:\s+and\s+allowances?)?|prompt\s+pay\s+discounts?|prior[- ]period\s+(?:gtn|gross[- ]to[- ]net)\s+adjustments?|other\s+(?:gtn|gross[- ]to[- ]net)\s+(?:deductions?|adjustments?|discounts?)|cash\s+discounts?\s+and\s+returns?)\b/i.test(lClean) && !/\b(?:%|rate)\b/i.test(l)) {
    return { key: "GTN_DISCOUNTS_OTHER", priority: prio, isSubTotal: /\btotal\s+other\s+(?:gtn|gross[- ]to[- ]net)\b/i.test(lClean) };
  }
  if (/\b(?:net\s+product\s+(?:sales|revenues?)|net\s+pharma(?:ceutical)?\s+(?:sales|revenues?)|net\s+commercial\s+(?:sales|revenues?))\b/i.test(lClean) && !/\b(?:margin|%|growth|partner|licensee)\b/i.test(l)) {
    return { key: "NET_PRODUCT_SALES", priority: prio };
  }

  // 2. Collaborations, Licensing & Royalties
  if (/\b(?:partner|licensee|underlying|covered)\s+(?:net\s+)?(?:product\s+)?(?:sales|revenues?)\b/i.test(lClean) && !/\b(?:%|rate|royalty)\b/i.test(l)) {
    return { key: "PARTNER_NET_SALES", priority: prio };
  }
  if (/\b(?:effective\s+|blended\s+|contractual\s+|weighted\s+average\s+)?royalty\s+rate\b/i.test(lClean)) {
    return { key: "ROYALTY_RATE", priority: prio };
  }
  if (/\b(?:royalty\s+(?:revenues?|income)|royalties\s+(?:earned|received))\b/i.test(lClean) && !/\b(?:%|rate|expense|paid|payable)\b/i.test(l)) {
    return { key: "ROYALTY_REVENUE", priority: prio };
  }
  if (/\b(?:collaboration(?:\s+and\s+licensing|\s+&\s+licensing)?|licensing(?:\s+and\s+milestone)?|milestone\s+and\s+collaboration|alliance)\s+(?:revenues?|income)\b/i.test(lClean) && !/\b(?:%|rate|expense)\b/i.test(l)) {
    return { key: "COLLAB_REVENUE", priority: prio };
  }

  // 3. Patent Cliff / Loss of Exclusivity (LOE)
  if (/\b(?:patent\s+cliff|loe|loss\s+of\s+exclusivity|patent[- ]expir(?:ing|ation))\s+(?:revenue\s+)?(?:exposure|%|share|pct|percentage)\b/i.test(lClean) || (/\b(?:patent\s+cliff|loe|loss\s+of\s+exclusivity)\b/i.test(lClean) && /%|\bexposure\b/i.test(l))) {
    return { key: "PATENT_CLIFF_EXPOSURE", priority: prio };
  }
  if (/\b(?:(?:loe|loss\s+of\s+exclusivity)(?:\s+(?:expir(?:ing|ation)|at[- ]risk|exposed))?|patent[- ]expir(?:ing|ation)|expiring[- ]patent|at[- ]risk\s+patent)\s+(?:product\s+)?(?:sales|revenues?)\b/i.test(lClean) && !/%|\bexposure\b/i.test(l)) {
    return { key: "LOE_REVENUE", priority: prio };
  }

  // 4. Clinical Pipeline PoS / LOA, Peak Sales & rNPV (RT59-04 & RT59-06!)
  const hasPosCue = /\b(?:pos|prob(?:ability)?(?:\s+of\s+success)?|transition(?:\s+prob(?:ability)?)?|success\s+rate)\b/i.test(lClean);
  // RT59-06: Restrict CUMULATIVE_POS so phase-qualified "Phase II Asset LOA" doesn't overwrite overall LOA (give overall prio 3, phase-qualified skip)
  if (
    (/\b(?:cumulative\s+(?:pos|probability\s+of\s+success)|overall\s+(?:pos|probability\s+of\s+success)|likelihood\s+of\s+approval|\bloa\b)\b/i.test(lClean)) &&
    !/\bphase\s*(?:1|2|3|i{1,3})[ab]?\b/i.test(lClean)
  ) {
    return { key: "CUMULATIVE_POS", priority: prio };
  }
  // RT59-06: Check combined clinical phases BEFORE single-phase checks so "Phase I/II to Phase III PoS" is never captured by PHASE3_POS!
  if (hasPosCue && /\bphase\s*(?:1|i)[ab]?\s*(?:\/|and|&|-)\s*(?:phase\s*)?(?:2|ii)[ab]?\b/i.test(lClean)) {
    return { key: "PHASE1_2_POS", priority: prio };
  }
  if (hasPosCue && /\bphase\s*(?:2|ii)[ab]?\s*(?:\/|and|&|-)\s*(?:phase\s*)?(?:3|iii)[ab]?\b/i.test(lClean)) {
    return { key: "PHASE2_3_POS", priority: prio };
  }
  if (hasPosCue && /\bphase\s*(?:1|i)[ab]?\b/i.test(lClean) && !/\bphase\s*(?:2|ii|3|iii)[ab]?\b/i.test(lClean.replace(/to\s+phase\s*(?:2|ii)[ab]?/gi, ""))) {
    return { key: "PHASE1_POS", priority: prio };
  }
  if (hasPosCue && /\bphase\s*(?:2|ii)[ab]?\b/i.test(lClean) && !/\bphase\s*(?:3|iii)[ab]?\b/i.test(lClean.replace(/to\s+phase\s*(?:3|iii)[ab]?/gi, ""))) {
    return { key: "PHASE2_POS", priority: prio };
  }
  if (hasPosCue && /\bphase\s*(?:3|iii)[ab]?\b/i.test(lClean)) {
    return { key: "PHASE3_POS", priority: prio };
  }
  if (/\b(?:nda|bla|fda|ema|regulatory|filing|approval)\s*(?:pos|prob(?:ability)?(?:\s+of\s+success)?|approval\s+rate|success\s+rate)\b/i.test(lClean)) {
    return { key: "APPROVAL_POS", priority: prio };
  }
  if (/\b(?:risk[- ]adjusted|probability[- ]adjusted|pos[- ]adjusted|weighted)\s+peak\s+(?:annual\s+)?(?:sales|revenues?)\b/i.test(lClean)) {
    return { key: "RISK_ADJ_PEAK_SALES", priority: prio };
  }
  if (/\b(?:unadjusted|unrisked|non[- ]risk[- ]adjusted|gross|projected)?\s*peak\s+(?:annual\s+)?(?:sales|revenues?)\b/i.test(lClean) && !/\b(?:risk[- ]adjusted|probability[- ]adjusted|pos[- ]adjusted)\b/i.test(l)) {
    return { key: "UNADJ_PEAK_SALES", priority: prio };
  }
  // RT59-04: eNPV (expected NPV) is probability-weighted rNPV, NEVER unrisked NPV!
  if (/\b(?:pipeline\s+|program\s+|asset\s+|total\s+)?(?:rnpv|enpv|risk[- ]adjusted\s+npv|risk[- ]adjusted\s+net\s+present\s+value|expected\s+npv)\b/i.test(lClean)) {
    return { key: "PIPELINE_RNPV", priority: prio };
  }
  if (/\b(?:unrisked|unadjusted|pre[- ]risk|commercial)\s+(?:npv|net\s+present\s+value)\b/i.test(lClean)) {
    return { key: "UNRISKED_NPV", priority: prio };
  }
  // RT59-18: Also accept "Unrisked R&D Cost" and "R&D Cost (PV)"!
  if (
    /\b(?:risk[- ]adjusted|unrisked|pv\s+of|discounted|present\s+value\s+of)\s+(?:r&d|clinical|development)\s+(?:costs?|spend|expenses?)\b/i.test(lClean) ||
    (/\b(?:r&d|clinical|development)\s+(?:costs?|spend)\b/i.test(lClean) && /\(\s*pv\s*\)/i.test(l))
  ) {
    return { key: "RISK_ADJ_RD_COST", priority: prio };
  }

  // 5. R&D Intensity, Gross Margin & Total Revenue
  if (/\b(?:r&d|research\s+and\s+development)\s+(?:intensity|as\s+(?:a\s+)?%\s+of\s+(?:revenue|sales)|%\s+of\s+(?:revenue|sales)|ratio)\b/i.test(lClean)) {
    return { key: "RD_INTENSITY", priority: prio };
  }
  if (/\b(?:total\s+|clinical\s+|biopharma\s+)?(?:r&d|research\s+and\s+development)\s*(?:expense|expenses|costs?|spend)?\b/i.test(lClean) && !/\b(?:%|intensity|ratio|risk[- ]adjusted|unrisked|pv\s+of|discounted|present\s+value|acquired|in-?process|ipr&d|credit|tax)\b/i.test(l) && !/\(\s*pv\s*\)/i.test(l)) {
    return { key: "RD_EXPENSE", priority: prio };
  }
  if (/\b(?:product\s+|commercial\s+|pharma\s+)?gross\s+margin\b/i.test(lClean) && !/\(\s*[$€£¥₹]|in\s+(?:millions?|billions?|thousands?)\b/i.test(l)) {
    return { key: "GROSS_MARGIN", priority: prio };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|sales|product\s+sales|products?\s+sold)|\bcogs\b)\b/i.test(lClean) && !/\b(?:%|margin|ratio)\b/i.test(l)) {
    return { key: "COGS", priority: prio };
  }
  if (/\b(?:total\s+|consolidated\s+)?(?:revenues?|net\s+revenues?)\b/i.test(lClean) && !/\b(?:product|gross|collaboration|licensing|royalty|loe|patent|peak|partner|growth|%|per\s+)\b/i.test(l)) {
    return { key: "TOTAL_REVENUE", priority: prio };
  }

  // 6. Biotech Liquidity & Clinical Cash Runway (RT59-05 & RT59-09!)
  if (/\b(?:cash\s+runway|liquidity\s+runway|implied\s+runway|runway)\b/i.test(lClean)) {
    const runwayUnit: "YEARS" | "MONTHS" | "QUARTERS" = /\b(?:quarters?|qtrs?\.?)\b/i.test(l)
      ? "QUARTERS"
      : /\b(?:months?|mos?\.?)\b/i.test(l)
        ? "MONTHS"
        : "YEARS";
    return { key: "CASH_RUNWAY", priority: prio, runwayUnit };
  }
  if (/\b(?:total\s+cash(?:\s+and\s+(?:marketable\s+securities|short-?term\s+investments|investments))?|cash,?\s+cash\s+equivalents\s+and\s+(?:marketable\s+securities|short-?term\s+investments)|total\s+liquidity)\b/i.test(lClean) && !/\b(?:burn|runway|flow|ratio|%)\b/i.test(l)) {
    return { key: "TOTAL_CASH_LIQUIDITY", priority: 3 };
  }
  if (/\b(?:cash\s+and\s+cash\s+equivalents|unrestricted\s+cash)\b/i.test(lClean) && !/\b(?:marketable|investments|burn|runway|flow|change|beginning|ending)\b/i.test(l)) {
    return { key: "CASH_EQUIV", priority: prio };
  }
  if (/\b(?:marketable\s+securities|short-?term\s+investments|available-?for-?sale\s+securities)\b/i.test(lClean) && !/\b(?:cash\s+and|burn|runway|gain|loss|unrealized)\b/i.test(l)) {
    return { key: "MARKETABLE_SEC", priority: prio };
  }
  if (/\b(?:operating\s+cash\s+burn|net\s+cash\s+burn|annual(?:ized)?\s+(?:operating\s+)?cash\s+burn|quarterly\s+(?:operating\s+)?cash\s+burn|cash\s+(?:provided\s+by\s*\/\s*)?used\s+in\s+operating\s+activities|operating\s+burn)\b/i.test(lClean) && !/\b(?:runway|rate\s+change|%)\b/i.test(l)) {
    const burnPeriodicity: "ANNUAL" | "QUARTERLY" | "PERIOD" = /\bannual(?:ized)?\b/i.test(l)
      ? "ANNUAL"
      : /\bquarterly\b/i.test(l)
        ? "QUARTERLY"
        : "PERIOD";
    const isCashFlowSign = /\bcash\s+(?:provided\s+by\s*\/\s*)?used\s+in\s+operating\s+activities\b/i.test(l);
    return { key: "OPERATING_CASH_BURN", priority: prio, burnPeriodicity, isCashFlowSign };
  }

  return null;
}

/** RT59-08: Strong pharma-specific anchors vs weak cross-sector keys (rebates, returns, royalties). */
const STRONG_PHARMA_ANCHOR_KEYS = new Set<PharmaKey>([
  "GROSS_PRODUCT_SALES",
  "TOTAL_GTN_DEDUCTIONS",
  "GTN_DISCOUNT_RATE",
  "PHASE1_POS",
  "PHASE1_2_POS",
  "PHASE2_POS",
  "PHASE2_3_POS",
  "PHASE3_POS",
  "APPROVAL_POS",
  "CUMULATIVE_POS",
  "UNADJ_PEAK_SALES",
  "RISK_ADJ_PEAK_SALES",
  "UNRISKED_NPV",
  "RISK_ADJ_RD_COST",
  "PIPELINE_RNPV",
  "LOE_REVENUE",
  "PATENT_CLIFF_EXPOSURE",
]);

function dedupRefs(refs: PharmaCellRef[]): PharmaCellRef[] {
  const seen = new Set<string>();
  const out: PharmaCellRef[] = [];
  for (const r of refs) {
    const k = `${r.sheet}!${r.address}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(r);
    }
  }
  return out;
}

export function runPharmaPipelineAudit(
  input: { pdfModel?: PdfExtractionResult; xlsxModel?: XlsxWorkbookModel },
  options?: PharmaAuditOptions,
): PharmaAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: PharmaAuditCheck[] = [];
  const schedule: PharmaPeriodSchedule[] = [];

  const emptyMetrics: PharmaAuditMetrics = {
    standardLabel: "ASC 730 / FDA-EMA Pharma, Biotech & MedTech Pipeline Economics",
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
  const nextId = () => `PHARMA-${checkIdx++}`;
  const detectedCurrencies = new Set<string>();
  let hasGtnSignals = false;
  let hasPipelineSignals = false;
  let hasIfrsSignals = false;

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

    // RT59-16: Scan rows 1..9 and prefer the row with the highest period-header count (>=2 beats stray single cell!)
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
    if (/\b(?:IAS\s*38|IFRS\s*15|EMA|IFRS)\b/i.test(bannerText)) hasIfrsSignals = true;

    // RT59-08: Reject Retail/CPG, Semiconductor/IP Licensing, Mining/Gold Royalties, Franchise/Media unless pharma banner anchored!
    const isNonPharmaBanner =
      /\b(?:reit|nareit|epra|same-?store\s+noi|saas|arr|mrr|basel\s+iii|cet1|airline|aviation|rasm|casm|telecom|arpu|revpar|usali|gmv|same-?store\s+sales|proved\s+reserves|smog|ferc|asc\s*980|rate\s+base|capacity\s+factor|asc\s+944|ifrs\s+17|cpg|consumer\s+packaged|retail|grocery|apparel|semiconductor|chip|silicon|mining|gold|metals|franchise|music|publishing|oil\s*&\s*gas|streaming)\b/i.test(
        bannerText,
      );
    const hasPharmaBannerAnchor =
      /\b(?:pharma(?:ceutical)?|biotech(?:nology)?|biopharma|medtech|therapeutics?|oncology|clinical\s+trial|pipeline|rnpv|enpv|gross[- ]to[- ]net|\bgtn\b|patent\s+cliff|\bloe\b|fda|ema|asc\s*730|royalty\s+pharma|biosciences?|life\s+sciences?)\b/i.test(
        bannerText,
      );

    const sheetCcy = options?.currency?.toUpperCase() ?? inferCurrencyFromText(bannerText) ?? "USD";
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;

    interface MappedRow {
      rowIdx: number;
      label: string;
      key: PharmaKey;
      priority: number;
      runwayUnit?: "YEARS" | "MONTHS" | "QUARTERS";
      burnPeriodicity?: "ANNUAL" | "QUARTERLY" | "PERIOD";
      isCashFlowSign?: boolean;
      isSubTotal?: boolean;
      sectionMoneyScale?: number;
    }

    const mappedRows: MappedRow[] = [];
    const distinctKeys = new Set<PharmaKey>();
    const strongAnchorsFound = new Set<PharmaKey>();
    let activeSectionMoneyScale: number | undefined;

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
        const secMoney = inferMoneyScaleFromText(label);
        if (secMoney !== undefined) activeSectionMoneyScale = secMoney;
        continue;
      }

      const cls = classifyPharmaRow(label);
      if (!cls) continue;
      distinctKeys.add(cls.key);
      if (STRONG_PHARMA_ANCHOR_KEYS.has(cls.key)) strongAnchorsFound.add(cls.key);
      mappedRows.push({
        rowIdx: r,
        label,
        key: cls.key,
        priority: cls.priority,
        runwayUnit: cls.runwayUnit,
        burnPeriodicity: cls.burnPeriodicity,
        isCashFlowSign: cls.isCashFlowSign,
        isSubTotal: cls.isSubTotal,
        sectionMoneyScale: activeSectionMoneyScale,
      });
    }

    if (distinctKeys.size < 2) continue;
    // RT59-08: Require a pharma banner anchor OR a strong pharma-specific row anchor; reject non-pharma banners unless pharma-anchored!
    if (strongAnchorsFound.size === 0 && !hasPharmaBannerAnchor) continue;
    if (isNonPharmaBanner && !hasPharmaBannerAnchor) continue;

    detectedCurrencies.add(sheetCcy);

    const bestRowByKey = new Map<PharmaKey, MappedRow>();
    const additiveRowsByKey = new Map<PharmaKey, MappedRow[]>();
    const ADDITIVE_GTN_KEYS = new Set<PharmaKey>(["GTN_REBATES", "GTN_CHARGEBACKS", "GTN_DISCOUNTS_OTHER"]);
    for (const mr of mappedRows) {
      if (ADDITIVE_GTN_KEYS.has(mr.key)) {
        const arr = additiveRowsByKey.get(mr.key) ?? [];
        arr.push(mr);
        additiveRowsByKey.set(mr.key, arr);
      }
      const prev = bestRowByKey.get(mr.key);
      if (!prev || mr.priority > prev.priority) bestRowByKey.set(mr.key, mr);
    }

    const RATE_KEYS = new Set<PharmaKey>([
      "GTN_DISCOUNT_RATE",
      "ROYALTY_RATE",
      "GROSS_MARGIN",
      "RD_INTENSITY",
      "PHASE1_POS",
      "PHASE1_2_POS",
      "PHASE2_POS",
      "PHASE2_3_POS",
      "PHASE3_POS",
      "APPROVAL_POS",
      "CUMULATIVE_POS",
      "PATENT_CLIFF_EXPOSURE",
    ]);

    for (const pc of periodCols) {
      const period = pc.period;
      const annFactor = inferAnnualizationFactor(period);

      // RT59-15: Detect whether this period column writes unformatted rates as whole percentages (>1 without %)
      let wholePctVotes = 0;
      let decimalPctVotes = 0;
      for (const rk of RATE_KEYS) {
        const mr = bestRowByKey.get(rk);
        if (!mr) continue;
        const c = (byRow.get(mr.rowIdx) ?? []).find((x) => x.col === pc.colIdx);
        if (!c || c.isPercentFmt || (c.numFmt ?? "").includes("%")) continue;
        const ev = cellEffectiveValue(c);
        if (typeof ev === "number" && Number.isFinite(ev) && ev !== 0) {
          if (Math.abs(ev) > 1 && Math.abs(ev) <= 100) wholePctVotes++;
          else if (Math.abs(ev) > 0 && Math.abs(ev) < 1) decimalPctVotes++;
        }
      }
      const colUsesWholePct = wholePctVotes > 0 && decimalPctVotes === 0;

      interface ReadSlot {
        value?: number;
        ref?: PharmaCellRef;
        refs?: PharmaCellRef[];
        err?: string;
        localScale: number;
        runwayUnit?: "YEARS" | "MONTHS" | "QUARTERS";
        burnPeriodicity?: "ANNUAL" | "QUARTERLY" | "PERIOD";
        isCashFlowSign?: boolean;
      }

      const slots = new Map<PharmaKey, ReadSlot>();

      const readSingleRow = (
        mr: MappedRow,
        kind: "MONEY" | "RATE" | "DURATION",
        opts?: { maxWholePct?: number; allowNeg?: boolean; minVal?: number; maxVal?: number },
      ): ReadSlot => {
        const rowCells = byRow.get(mr.rowIdx) ?? [];
        const cell = rowCells.find((c) => c.col === pc.colIdx);
        if (!cell) return { localScale: sheetMoneyScale };
        const ref: PharmaCellRef = { sheet: sheet.name, address: cell.address, label: mr.label };
        const err = cellErrorCode(cell);
        if (err) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: `${mr.key}_ERR`,
            label: `${mr.label} Formula Error (${period})`,
            expected: "Valid Numeric Value",
            actual: err,
            variance: 0,
            unit: "TEXT",
            status: "FAIL",
            detail: `Cell ${sheet.name}!${cell.address} evaluates to Excel error ${err}; dependent Pharma/Biotech proofs halted to prevent silent zero fallback.`,
            refs: [ref],
          });
          return { ref, refs: [ref], err, localScale: sheetMoneyScale };
        }

        const parsed = parseNumericWithCurrency(cell, {
          isPercent: kind === "RATE",
          isDuration: kind === "DURATION",
        });
        if (parsed.explicitCcy && parsed.explicitCcy !== sheetCcy) {
          const msg = `${sheet.name}!${cell.address} (${period}) uses explicit currency ${parsed.explicitCcy} vs sheet currency ${sheetCcy}.`;
          if (!warnings.includes(msg)) warnings.push(msg);
        }
        if (parsed.value === undefined) return { ref, refs: [ref], localScale: sheetMoneyScale };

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
              accountKey: `${mr.key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: scaled,
              variance: scaled,
              unit: "CURRENCY",
              status: "FAIL",
              detail: `${mr.label} (${formatPharmaMoney(scaled, sheetCcy)}) cannot be negative; suppressed from schedule and dependent proofs.`,
              refs: [ref],
            });
            return { ref, refs: [ref], err: "DOMAIN_NEG", localScale };
          }
          return {
            value: scaled,
            ref,
            refs: [ref],
            localScale,
            burnPeriodicity: mr.burnPeriodicity,
            isCashFlowSign: mr.isCashFlowSign,
          };
        }

        if (kind === "RATE") {
          const rate = normalizeRateValue(parsed.value, cell, parsed.hadPercentSign, opts?.maxWholePct ?? 100, colUsesWholePct);
          const minV = opts?.minVal ?? -1;
          const maxV = opts?.maxVal ?? 5;
          if (rate < minV || rate > maxV) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${mr.key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: `${fmtPct(minV)}..${fmtPct(maxV)}`,
              actual: rate,
              variance: rate,
              unit: "PERCENT",
              status: "FAIL",
              detail: `${mr.label} (${fmtPct(rate)}) falls outside valid economic range [${fmtPct(minV)}, ${fmtPct(maxV)}].`,
              refs: [ref],
            });
            return { ref, refs: [ref], err: "DOMAIN_RANGE", localScale: 1 };
          }
          return { value: rate, ref, refs: [ref], localScale: 1 };
        }

        const runwayUnit = parsed.inlineUnit ?? mr.runwayUnit ?? "YEARS";
        if (parsed.value < 0) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: `${mr.key}_ERR`,
            label: `${mr.label} Domain Violation (${period})`,
            expected: ">= 0",
            actual: parsed.value,
            variance: parsed.value,
            unit: runwayUnit,
            status: "FAIL",
            detail: `Cash Runway (${parsed.value.toFixed(2)} ${runwayUnit.toLowerCase()}) cannot be negative.`,
            refs: [ref],
          });
          return { ref, refs: [ref], err: "DOMAIN_NEG", localScale: 1, runwayUnit };
        }
        return { value: parsed.value, ref, refs: [ref], localScale: 1, runwayUnit };
      };

      const readKey = (
        key: PharmaKey,
        kind: "MONEY" | "RATE" | "DURATION",
        opts?: { maxWholePct?: number; allowNeg?: boolean; minVal?: number; maxVal?: number },
      ): ReadSlot => {
        const mr = bestRowByKey.get(key);
        if (!mr) return { localScale: sheetMoneyScale };
        return readSingleRow(mr, kind, opts);
      };

      // RT59-02: Accumulate all non-subtotal rows for additive GTN buckets (halting on any error!)
      const readAdditiveGtnKey = (key: PharmaKey): ReadSlot => {
        const rows = additiveRowsByKey.get(key) ?? [];
        if (rows.length === 0) return { localScale: sheetMoneyScale };
        const subTotals = rows.filter((r) => r.isSubTotal);
        const targetRows = subTotals.length > 0 ? [subTotals[0]!] : rows;
        let sum = 0;
        let anyVal = false;
        let err: string | undefined;
        let maxScale = sheetMoneyScale;
        const refs: PharmaCellRef[] = [];
        for (const r of targetRows) {
          const sl = readSingleRow(r, "MONEY", { allowNeg: true });
          if (sl.ref) refs.push(sl.ref);
          if (sl.localScale > maxScale) maxScale = sl.localScale;
          if (sl.err) {
            err = sl.err;
          } else if (sl.value !== undefined) {
            sum += sl.value;
            anyVal = true;
          }
        }
        if (err) return { ref: refs[0], refs, err, localScale: maxScale };
        return { value: anyVal ? sum : undefined, ref: refs[0], refs, localScale: maxScale };
      };

      // Read all keys with strict domain bounds
      slots.set("GROSS_PRODUCT_SALES", readKey("GROSS_PRODUCT_SALES", "MONEY", { allowNeg: false }));
      slots.set("GTN_REBATES", readAdditiveGtnKey("GTN_REBATES"));
      slots.set("GTN_CHARGEBACKS", readAdditiveGtnKey("GTN_CHARGEBACKS"));
      slots.set("GTN_DISCOUNTS_OTHER", readAdditiveGtnKey("GTN_DISCOUNTS_OTHER"));
      slots.set("TOTAL_GTN_DEDUCTIONS", readKey("TOTAL_GTN_DEDUCTIONS", "MONEY", { allowNeg: true }));
      slots.set("NET_PRODUCT_SALES", readKey("NET_PRODUCT_SALES", "MONEY", { allowNeg: false }));
      slots.set("GTN_DISCOUNT_RATE", readKey("GTN_DISCOUNT_RATE", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("COLLAB_REVENUE", readKey("COLLAB_REVENUE", "MONEY", { allowNeg: false }));
      slots.set("ROYALTY_REVENUE", readKey("ROYALTY_REVENUE", "MONEY", { allowNeg: false }));
      slots.set("TOTAL_REVENUE", readKey("TOTAL_REVENUE", "MONEY", { allowNeg: false }));
      slots.set("PARTNER_NET_SALES", readKey("PARTNER_NET_SALES", "MONEY", { allowNeg: false }));
      slots.set("ROYALTY_RATE", readKey("ROYALTY_RATE", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("COGS", readKey("COGS", "MONEY", { allowNeg: true }));
      slots.set("GROSS_MARGIN", readKey("GROSS_MARGIN", "RATE", { minVal: -2.0, maxVal: 1.0 }));
      slots.set("RD_EXPENSE", readKey("RD_EXPENSE", "MONEY", { allowNeg: true }));
      // RT59-15: Early-stage biotech with $2M collab rev & $100M R&D has 5,000% R&D intensity -> allow up to 10,000%!
      slots.set("RD_INTENSITY", readKey("RD_INTENSITY", "RATE", { minVal: 0, maxVal: 100.0, maxWholePct: 10000 }));
      slots.set("PHASE1_POS", readKey("PHASE1_POS", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("PHASE1_2_POS", readKey("PHASE1_2_POS", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("PHASE2_POS", readKey("PHASE2_POS", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("PHASE2_3_POS", readKey("PHASE2_3_POS", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("PHASE3_POS", readKey("PHASE3_POS", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("APPROVAL_POS", readKey("APPROVAL_POS", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("CUMULATIVE_POS", readKey("CUMULATIVE_POS", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("UNADJ_PEAK_SALES", readKey("UNADJ_PEAK_SALES", "MONEY", { allowNeg: false }));
      slots.set("RISK_ADJ_PEAK_SALES", readKey("RISK_ADJ_PEAK_SALES", "MONEY", { allowNeg: false }));
      slots.set("UNRISKED_NPV", readKey("UNRISKED_NPV", "MONEY", { allowNeg: true }));
      slots.set("RISK_ADJ_RD_COST", readKey("RISK_ADJ_RD_COST", "MONEY", { allowNeg: true }));
      slots.set("PIPELINE_RNPV", readKey("PIPELINE_RNPV", "MONEY", { allowNeg: true }));
      slots.set("LOE_REVENUE", readKey("LOE_REVENUE", "MONEY", { allowNeg: false }));
      slots.set("PATENT_CLIFF_EXPOSURE", readKey("PATENT_CLIFF_EXPOSURE", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("CASH_EQUIV", readKey("CASH_EQUIV", "MONEY", { allowNeg: false }));
      slots.set("MARKETABLE_SEC", readKey("MARKETABLE_SEC", "MONEY", { allowNeg: false }));
      slots.set("TOTAL_CASH_LIQUIDITY", readKey("TOTAL_CASH_LIQUIDITY", "MONEY", { allowNeg: false }));
      slots.set("OPERATING_CASH_BURN", readKey("OPERATING_CASH_BURN", "MONEY", { allowNeg: true }));
      slots.set("CASH_RUNWAY", readKey("CASH_RUNWAY", "DURATION"));

      const get = (k: PharmaKey) => slots.get(k)!;
      const moneyTol = (base: number, localScale: number): number => {
        if (options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0) {
          return Math.max(options.materiality, 1e-6 * Math.max(1, Math.abs(base)));
        }
        return Math.max(0.015 * localScale, 0.005 * Math.abs(base));
      };
      const pctTol = (expected: number): number => Math.max(0.0025, 0.005 * Math.abs(expected));

      const grossSales = get("GROSS_PRODUCT_SALES");
      const rebates = get("GTN_REBATES");
      const chargebacks = get("GTN_CHARGEBACKS");
      const discOther = get("GTN_DISCOUNTS_OTHER");
      const totalGtn = get("TOTAL_GTN_DEDUCTIONS");
      const netSales = get("NET_PRODUCT_SALES");
      const gtnRate = get("GTN_DISCOUNT_RATE");

      // RT59-03: Preserve signed favorable prior-period GTN true-ups by inferring table sign convention!
      const gtnComponentKeys: PharmaKey[] = ["GTN_REBATES", "GTN_CHARGEBACKS", "GTN_DISCOUNTS_OTHER"];
      const anyGtnCompErr = gtnComponentKeys.some((k) => get(k).err !== undefined);
      const presentGtnComps = gtnComponentKeys.filter((k) => get(k).value !== undefined);
      const signedSumGtnComps =
        presentGtnComps.length > 0 && !anyGtnCompErr
          ? presentGtnComps.reduce((acc, k) => acc + get(k).value!, 0)
          : undefined;

      // Determine whether GTN deductions are presented as negative numbers (-1) or positive numbers (+1)
      let gtnSignMult = 1;
      if (totalGtn.value !== undefined && totalGtn.value !== 0) {
        gtnSignMult = totalGtn.value < 0 ? -1 : 1;
      } else if (signedSumGtnComps !== undefined && signedSumGtnComps !== 0) {
        gtnSignMult = signedSumGtnComps < 0 ? -1 : 1;
      }
      const sumGtnCompsMag = signedSumGtnComps !== undefined ? signedSumGtnComps * gtnSignMult : undefined;
      const gtnCompRefs = dedupRefs(presentGtnComps.flatMap((k) => get(k).refs ?? []));

      // 1A. Total GTN Deductions Sum Proof
      if (sumGtnCompsMag !== undefined && totalGtn.value !== undefined && !totalGtn.err) {
        hasGtnSignals = true;
        const actualTotMag = totalGtn.value * gtnSignMult;
        const variance = actualTotMag - sumGtnCompsMag;
        const tol = moneyTol(Math.max(Math.abs(sumGtnCompsMag), Math.abs(actualTotMag)), totalGtn.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_GTN_TOTAL_PROOF",
          label: `Gross-to-Net Deductions Sum (${period})`,
          expected: sumGtnCompsMag,
          actual: actualTotMag,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Sum of signed itemized GTN deductions = ${formatPharmaMoney(sumGtnCompsMag, sheetCcy)} vs reported Total GTN Deductions ${formatPharmaMoney(actualTotMag, sheetCcy)} (var ${formatPharmaMoney(variance, sheetCcy)}).`,
          refs: dedupRefs([...gtnCompRefs, totalGtn.ref!]),
        });
      }

      // 1B. Gross-to-Net Revenue Bridge Proof
      const effGtnDed =
        totalGtn.err !== undefined
          ? undefined
          : totalGtn.value !== undefined
            ? totalGtn.value * gtnSignMult
            : sumGtnCompsMag;
      const gtnBlockedByErr = totalGtn.err !== undefined || (totalGtn.value === undefined && anyGtnCompErr);
      if (
        grossSales.value !== undefined &&
        netSales.value !== undefined &&
        effGtnDed !== undefined &&
        !grossSales.err &&
        !netSales.err &&
        !gtnBlockedByErr
      ) {
        hasGtnSignals = true;
        const expNet = grossSales.value - effGtnDed;
        const variance = netSales.value - expNet;
        const tol = moneyTol(grossSales.value, netSales.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_GTN_BRIDGE_PROOF",
          label: `Gross-to-Net Revenue Bridge (${period})`,
          expected: expNet,
          actual: netSales.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Gross Product Sales (${formatPharmaMoney(grossSales.value, sheetCcy)}) − GTN Deductions (${formatPharmaMoney(effGtnDed, sheetCcy)}) = ${formatPharmaMoney(expNet, sheetCcy)} vs reported Net Product Sales ${formatPharmaMoney(netSales.value, sheetCcy)}.`,
          refs: dedupRefs([grossSales.ref!, ...(totalGtn.ref ? [totalGtn.ref] : gtnCompRefs), netSales.ref!]),
        });
      }

      // 2. GTN Discount Rate Proof
      const gtnNumForRate =
        effGtnDed !== undefined
          ? effGtnDed
          : !gtnBlockedByErr && grossSales.value !== undefined && netSales.value !== undefined && !netSales.err
            ? grossSales.value - netSales.value
            : undefined;
      if (
        gtnRate.value !== undefined &&
        grossSales.value !== undefined &&
        grossSales.value > 0 &&
        gtnNumForRate !== undefined &&
        !gtnRate.err &&
        !grossSales.err &&
        !gtnBlockedByErr
      ) {
        hasGtnSignals = true;
        const expRate = gtnNumForRate / grossSales.value;
        const variance = gtnRate.value - expRate;
        const tol = pctTol(expRate);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_GTN_RATE_PROOF",
          label: `Gross-to-Net Discount Rate (${period})`,
          expected: expRate,
          actual: gtnRate.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `GTN Deductions (${formatPharmaMoney(gtnNumForRate, sheetCcy)}) / Gross Product Sales (${formatPharmaMoney(grossSales.value, sheetCcy)}) = ${fmtPct(expRate)} vs reported ${fmtPct(gtnRate.value)}.`,
          refs: dedupRefs([
            grossSales.ref!,
            ...(totalGtn.ref ? [totalGtn.ref] : gtnCompRefs.length > 0 ? gtnCompRefs : netSales.ref ? [netSales.ref] : []),
            gtnRate.ref!,
          ]),
        });
      }

      // 3. Total Pharma Revenue Mix Proof
      const collab = get("COLLAB_REVENUE");
      const royalty = get("ROYALTY_REVENUE");
      const totRev = get("TOTAL_REVENUE");
      if (
        totRev.value !== undefined &&
        netSales.value !== undefined &&
        (collab.value !== undefined || royalty.value !== undefined) &&
        !totRev.err &&
        !netSales.err &&
        !collab.err &&
        !royalty.err
      ) {
        const expTot = netSales.value + (collab.value ?? 0) + (royalty.value ?? 0);
        const variance = totRev.value - expTot;
        const tol = moneyTol(totRev.value, totRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_TOTAL_REV_PROOF",
          label: `Total Pharma Revenue Mix (${period})`,
          expected: expTot,
          actual: totRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Net Product Sales (${formatPharmaMoney(netSales.value, sheetCcy)})${collab.value !== undefined ? ` + Collaboration (${formatPharmaMoney(collab.value, sheetCcy)})` : ""}${royalty.value !== undefined ? ` + Royalty (${formatPharmaMoney(royalty.value, sheetCcy)})` : ""} = ${formatPharmaMoney(expTot, sheetCcy)} vs Total Revenue ${formatPharmaMoney(totRev.value, sheetCcy)}.`,
          refs: dedupRefs([netSales.ref!, collab.ref!, royalty.ref!, totRev.ref!].filter(Boolean)),
        });
      }

      // 4. Royalty Revenue Proof
      const partnerSales = get("PARTNER_NET_SALES");
      const royaltyRate = get("ROYALTY_RATE");
      if (
        partnerSales.value !== undefined &&
        royaltyRate.value !== undefined &&
        royalty.value !== undefined &&
        !partnerSales.err &&
        !royaltyRate.err &&
        !royalty.err
      ) {
        const expRoy = partnerSales.value * royaltyRate.value;
        const variance = royalty.value - expRoy;
        const tol = moneyTol(expRoy, royalty.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_ROYALTY_PROOF",
          label: `Royalty Revenue Proof (${period})`,
          expected: expRoy,
          actual: royalty.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Partner Net Sales (${formatPharmaMoney(partnerSales.value, sheetCcy)}) × Royalty Rate (${fmtPct(royaltyRate.value)}) = ${formatPharmaMoney(expRoy, sheetCcy)} vs reported Royalty Revenue ${formatPharmaMoney(royalty.value, sheetCcy)}.`,
          refs: dedupRefs([partnerSales.ref!, royaltyRate.ref!, royalty.ref!]),
        });
      }

      // 5. Product Gross Margin Proof (RT59-07: NEVER fall back to Total Revenue when Net Product Sales errored!)
      const cogs = get("COGS");
      const gm = get("GROSS_MARGIN");
      const gmRevBlocked = netSales.err !== undefined || (netSales.value === undefined && totRev.err !== undefined);
      const gmRevSlot = netSales.value !== undefined ? netSales : totRev;
      if (
        gm.value !== undefined &&
        cogs.value !== undefined &&
        gmRevSlot.value !== undefined &&
        gmRevSlot.value > 0 &&
        !gm.err &&
        !cogs.err &&
        !gmRevBlocked
      ) {
        const cogsMag = Math.abs(cogs.value);
        const expGm = (gmRevSlot.value - cogsMag) / gmRevSlot.value;
        const variance = gm.value - expGm;
        const tol = pctTol(expGm);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_GROSS_MARGIN_PROOF",
          label: `Product Gross Margin Proof (${period})`,
          expected: expGm,
          actual: gm.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `(${formatPharmaMoney(gmRevSlot.value, sheetCcy)} − COGS ${formatPharmaMoney(cogsMag, sheetCcy)}) / ${formatPharmaMoney(gmRevSlot.value, sheetCcy)} = ${fmtPct(expGm)} vs reported ${fmtPct(gm.value)}.`,
          refs: dedupRefs([gmRevSlot.ref!, cogs.ref!, gm.ref!]),
        });
      }

      // 6. R&D Intensity Proof
      const rd = get("RD_EXPENSE");
      const rdInt = get("RD_INTENSITY");
      const rdRevSlot = totRev.value !== undefined ? totRev : netSales;
      const rdRevBlocked = totRev.err !== undefined || (totRev.value === undefined && netSales.err !== undefined);
      if (
        rdInt.value !== undefined &&
        rd.value !== undefined &&
        rdRevSlot.value !== undefined &&
        rdRevSlot.value > 0 &&
        !rdInt.err &&
        !rd.err &&
        !rdRevBlocked
      ) {
        const rdMag = Math.abs(rd.value);
        const expRdInt = rdMag / rdRevSlot.value;
        const variance = rdInt.value - expRdInt;
        const tol = pctTol(expRdInt);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_RD_INTENSITY_PROOF",
          label: `R&D Intensity Proof (${period})`,
          expected: expRdInt,
          actual: rdInt.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `R&D Expense (${formatPharmaMoney(rdMag, sheetCcy)}) / Revenue (${formatPharmaMoney(rdRevSlot.value, sheetCcy)}) = ${fmtPct(expRdInt)} vs reported ${fmtPct(rdInt.value)}.`,
          refs: dedupRefs([rd.ref!, rdRevSlot.ref!, rdInt.ref!]),
        });
      }

      // 7. Clinical Phase Cumulative PoS (LOA) Proof (RT59-06: Includes Phase I/II and Phase II/III!)
      const phKeys: PharmaKey[] = ["PHASE1_POS", "PHASE1_2_POS", "PHASE2_POS", "PHASE2_3_POS", "PHASE3_POS", "APPROVAL_POS"];
      const anyPhErr = phKeys.some((k) => get(k).err !== undefined);
      const presentPh = phKeys.filter((k) => get(k).value !== undefined);
      const cumPos = get("CUMULATIVE_POS");
      if (presentPh.length >= 2 && cumPos.value !== undefined && !anyPhErr && !cumPos.err) {
        hasPipelineSignals = true;
        const expCum = presentPh.reduce((prod, k) => prod * get(k).value!, 1);
        const variance = cumPos.value - expCum;
        const tol = pctTol(expCum);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_CUMULATIVE_POS_PROOF",
          label: `Clinical Cumulative PoS / LOA Proof (${period})`,
          expected: expCum,
          actual: cumPos.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Π(${presentPh.map((k) => fmtPct(get(k).value!)).join(" × ")}) = ${fmtPct(expCum)} vs reported Cumulative PoS / LOA ${fmtPct(cumPos.value)}.`,
          refs: dedupRefs([...presentPh.map((k) => get(k).ref!), cumPos.ref!]),
        });
      }

      // 8. Risk-Adjusted Peak Sales Proof
      const effPos =
        cumPos.err !== undefined
          ? undefined
          : cumPos.value !== undefined
            ? cumPos.value
            : !anyPhErr && presentPh.length >= 2
              ? presentPh.reduce((p, k) => p * get(k).value!, 1)
              : undefined;
      const effPosRefs =
        cumPos.ref !== undefined ? [cumPos.ref] : presentPh.map((k) => get(k).ref!).filter(Boolean);
      const unadjPeak = get("UNADJ_PEAK_SALES");
      const riskPeak = get("RISK_ADJ_PEAK_SALES");
      if (
        unadjPeak.value !== undefined &&
        riskPeak.value !== undefined &&
        effPos !== undefined &&
        !unadjPeak.err &&
        !riskPeak.err &&
        !cumPos.err &&
        !(cumPos.value === undefined && anyPhErr)
      ) {
        hasPipelineSignals = true;
        const expRiskPeak = unadjPeak.value * effPos;
        const variance = riskPeak.value - expRiskPeak;
        const tol = moneyTol(expRiskPeak, riskPeak.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_RISK_ADJ_PEAK_PROOF",
          label: `Risk-Adjusted Peak Sales Proof (${period})`,
          expected: expRiskPeak,
          actual: riskPeak.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Peak Sales (${formatPharmaMoney(unadjPeak.value, sheetCcy)}) × Cumulative PoS (${fmtPct(effPos)}) = ${formatPharmaMoney(expRiskPeak, sheetCcy)} vs reported ${formatPharmaMoney(riskPeak.value, sheetCcy)}.`,
          refs: dedupRefs([unadjPeak.ref!, ...effPosRefs, riskPeak.ref!]),
        });
      }

      // 9. Pipeline rNPV Proof
      const unriskedNpv = get("UNRISKED_NPV");
      const riskRdCost = get("RISK_ADJ_RD_COST");
      const rnpv = get("PIPELINE_RNPV");
      if (
        unriskedNpv.value !== undefined &&
        rnpv.value !== undefined &&
        effPos !== undefined &&
        !unriskedNpv.err &&
        !rnpv.err &&
        !riskRdCost.err &&
        !cumPos.err &&
        !(cumPos.value === undefined && anyPhErr)
      ) {
        hasPipelineSignals = true;
        const rdCostMag = riskRdCost.value !== undefined ? Math.abs(riskRdCost.value) : 0;
        const expRnpv = unriskedNpv.value * effPos - rdCostMag;
        const variance = rnpv.value - expRnpv;
        const tol = moneyTol(Math.max(Math.abs(expRnpv), Math.abs(unriskedNpv.value * effPos)), rnpv.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_RNPV_PROOF",
          label: `Pipeline rNPV Valuation Proof (${period})`,
          expected: expRnpv,
          actual: rnpv.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Unrisked NPV (${formatPharmaMoney(unriskedNpv.value, sheetCcy)}) × Cumulative PoS (${fmtPct(effPos)})${rdCostMag > 0 ? ` − Risk-Adj R&D Cost (${formatPharmaMoney(rdCostMag, sheetCcy)})` : ""} = ${formatPharmaMoney(expRnpv, sheetCcy)} vs reported rNPV ${formatPharmaMoney(rnpv.value, sheetCcy)}.`,
          refs: dedupRefs([unriskedNpv.ref!, ...effPosRefs, ...(riskRdCost.ref ? [riskRdCost.ref] : []), rnpv.ref!]),
        });
      }

      // 10. Patent Cliff / LOE Revenue Exposure Proof (RT59-07: block fallback on Net Product Sales error!)
      const loeRev = get("LOE_REVENUE");
      const cliffPct = get("PATENT_CLIFF_EXPOSURE");
      const cliffDenomBlocked = netSales.err !== undefined || (netSales.value === undefined && totRev.err !== undefined);
      const cliffDenomSlot = netSales.value !== undefined ? netSales : totRev;
      if (
        loeRev.value !== undefined &&
        cliffPct.value !== undefined &&
        cliffDenomSlot.value !== undefined &&
        cliffDenomSlot.value > 0 &&
        !loeRev.err &&
        !cliffPct.err &&
        !cliffDenomBlocked
      ) {
        const expCliff = loeRev.value / cliffDenomSlot.value;
        const variance = cliffPct.value - expCliff;
        const tol = pctTol(expCliff);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_PATENT_CLIFF_PROOF",
          label: `Patent Cliff / LOE Revenue Exposure (${period})`,
          expected: expCliff,
          actual: cliffPct.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `LOE Expiring Revenue (${formatPharmaMoney(loeRev.value, sheetCcy)}) / Product Revenue (${formatPharmaMoney(cliffDenomSlot.value, sheetCcy)}) = ${fmtPct(expCliff)} vs reported ${fmtPct(cliffPct.value)}.`,
          refs: dedupRefs([loeRev.ref!, cliffDenomSlot.ref!, cliffPct.ref!]),
        });
      }

      // 11. Biotech Liquidity Sum Proof
      const cashEq = get("CASH_EQUIV");
      const mktSec = get("MARKETABLE_SEC");
      const totCash = get("TOTAL_CASH_LIQUIDITY");
      if (
        cashEq.value !== undefined &&
        mktSec.value !== undefined &&
        totCash.value !== undefined &&
        !cashEq.err &&
        !mktSec.err &&
        !totCash.err
      ) {
        const expLiq = cashEq.value + mktSec.value;
        const variance = totCash.value - expLiq;
        const tol = moneyTol(expLiq, totCash.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_LIQUIDITY_SUM_PROOF",
          label: `Cash & Marketable Securities Sum (${period})`,
          expected: expLiq,
          actual: totCash.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Cash & Equivalents (${formatPharmaMoney(cashEq.value, sheetCcy)}) + Marketable Securities (${formatPharmaMoney(mktSec.value, sheetCcy)}) = ${formatPharmaMoney(expLiq, sheetCcy)} vs Total Liquidity ${formatPharmaMoney(totCash.value, sheetCcy)}.`,
          refs: dedupRefs([cashEq.ref!, mktSec.ref!, totCash.ref!]),
        });
      }

      // 12. Clinical-Stage Cash Runway Proof (RT59-05 burn periodicity & cash-flow inflow guard + RT59-09 Quarters!)
      const burn = get("OPERATING_CASH_BURN");
      const runway = get("CASH_RUNWAY");
      const effLiquidity =
        totCash.err !== undefined
          ? undefined
          : totCash.value !== undefined
            ? totCash.value
            : !cashEq.err && !mktSec.err && (cashEq.value !== undefined || mktSec.value !== undefined)
              ? (cashEq.value ?? 0) + (mktSec.value ?? 0)
              : undefined;
      const effLiqRefs = totCash.ref
        ? [totCash.ref]
        : [cashEq.ref, mktSec.ref].filter((r): r is PharmaCellRef => Boolean(r));

      // RT59-05: Positive "Cash Used in Operating Activities" is net cash PROVIDED (inflow, zero burn)!
      const burnMag =
        burn.value === undefined
          ? undefined
          : burn.isCashFlowSign
            ? burn.value < 0
              ? -burn.value
              : 0
            : Math.abs(burn.value);
      const burnAnnFactor =
        burn.burnPeriodicity === "ANNUAL" ? 1 : burn.burnPeriodicity === "QUARTERLY" ? 4 : annFactor;

      if (
        runway.value !== undefined &&
        effLiquidity !== undefined &&
        burnMag !== undefined &&
        burnMag > 0 &&
        !runway.err &&
        !burn.err &&
        !totCash.err &&
        !(totCash.value === undefined && (cashEq.err !== undefined || mktSec.err !== undefined))
      ) {
        const annBurn = burnMag * burnAnnFactor;
        const unit = runway.runwayUnit ?? "YEARS";
        const expRunwayYears = effLiquidity / annBurn;
        const expRunway = unit === "MONTHS" ? expRunwayYears * 12 : unit === "QUARTERS" ? expRunwayYears * 4 : expRunwayYears;
        const variance = runway.value - expRunway;
        const tol =
          unit === "MONTHS"
            ? Math.max(0.25, 0.01 * expRunway)
            : unit === "QUARTERS"
              ? Math.max(0.1, 0.01 * expRunway)
              : Math.max(0.05, 0.01 * expRunway);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_CASH_RUNWAY_PROOF",
          label: `Clinical Cash Runway Proof (${period})`,
          expected: expRunway,
          actual: runway.value,
          variance,
          unit,
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Total Liquidity (${formatPharmaMoney(effLiquidity, sheetCcy)}) / Annualized Burn (${formatPharmaMoney(annBurn, sheetCcy)}${burnAnnFactor !== 1 ? ` = ${formatPharmaMoney(burnMag, sheetCcy)} × ${burnAnnFactor.toFixed(2)}` : ""}) = ${expRunway.toFixed(2)} ${unit.toLowerCase()} vs reported ${runway.value.toFixed(2)} ${unit.toLowerCase()}.`,
          refs: dedupRefs([...effLiqRefs, burn.ref!, runway.ref!]),
        });
      }

      // Compute normalized schedule values for watches & summary
      const impliedGtnRate =
        gtnRate.value !== undefined
          ? gtnRate.value
          : grossSales.value !== undefined && grossSales.value > 0 && gtnNumForRate !== undefined && !gtnBlockedByErr
            ? gtnNumForRate / grossSales.value
            : undefined;
      const impliedRdInt =
        rdInt.value !== undefined
          ? rdInt.value
          : rd.value !== undefined && rdRevSlot.value !== undefined && rdRevSlot.value > 0 && !rdRevBlocked
            ? Math.abs(rd.value) / rdRevSlot.value
            : undefined;
      const impliedCliffPct =
        cliffPct.value !== undefined
          ? cliffPct.value
          : loeRev.value !== undefined && cliffDenomSlot.value !== undefined && cliffDenomSlot.value > 0 && !cliffDenomBlocked
            ? loeRev.value / cliffDenomSlot.value
            : undefined;
      const impliedRunwayYears =
        runway.value !== undefined
          ? runway.runwayUnit === "MONTHS"
            ? runway.value / 12
            : runway.runwayUnit === "QUARTERS"
              ? runway.value / 4
              : runway.value
          : effLiquidity !== undefined && burnMag !== undefined && burnMag > 0
            ? effLiquidity / (burnMag * burnAnnFactor)
            : undefined;

      // 4 Independent AMBER Pharma/Biotech Risk Watches
      if (impliedRunwayYears !== undefined && impliedRunwayYears < 1.5) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_RUNWAY_WATCH",
          label: `Cash Runway Going-Concern Watch (${period})`,
          expected: ">= 1.50 years (18 months)",
          actual: impliedRunwayYears,
          variance: impliedRunwayYears - 1.5,
          unit: "YEARS",
          status: "WARNING",
          detail: `Implied cash runway is ${impliedRunwayYears.toFixed(2)} years (${(impliedRunwayYears * 12).toFixed(1)} months), below the 18-month biotech ASC 205-40 going-concern & dilutive equity-financing threshold.`,
          refs: dedupRefs([...effLiqRefs, ...(burn.ref ? [burn.ref] : []), ...(runway.ref ? [runway.ref] : [])]),
        });
      }
      if (impliedCliffPct !== undefined && impliedCliffPct > 0.35) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_PATENT_CLIFF_WATCH",
          label: `Patent Cliff / LOE Concentration Watch (${period})`,
          expected: "<= 35.00%",
          actual: impliedCliffPct,
          variance: impliedCliffPct - 0.35,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Patent-expiring (LOE) revenue accounts for ${fmtPct(impliedCliffPct)} of product revenue (> 35% institutional concentration threshold).`,
          refs: dedupRefs([loeRev.ref, cliffDenomSlot.ref, cliffPct.ref].filter((r): r is PharmaCellRef => Boolean(r))),
        });
      }
      if (impliedGtnRate !== undefined && impliedGtnRate > 0.5) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_GTN_EROSION_WATCH",
          label: `Gross-to-Net Rebate Erosion Watch (${period})`,
          expected: "<= 50.00%",
          actual: impliedGtnRate,
          variance: impliedGtnRate - 0.5,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Gross-to-Net discount rate is ${fmtPct(impliedGtnRate)} (> 50% threshold) — elevated PBM rebate, 340B chargeback, or IRA inflation-penalty price erosion risk.`,
          refs: dedupRefs([grossSales.ref, totalGtn.ref, netSales.ref, gtnRate.ref].filter((r): r is PharmaCellRef => Boolean(r))),
        });
      }
      // RT59-18: Commercial R&D intensity > 40% OR clinical-stage pre-revenue R&D > 75% of operating burn!
      const rdMagVal = rd.value !== undefined ? Math.abs(rd.value) : undefined;
      const annRd = rdMagVal !== undefined ? rdMagVal * annFactor : undefined;
      const annBurnForRd = burnMag !== undefined && burnMag > 0 ? burnMag * burnAnnFactor : undefined;
      if (impliedRdInt !== undefined && impliedRdInt > 0.4) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_RD_INTENSITY_WATCH",
          label: `Elevated R&D Spend Intensity Watch (${period})`,
          expected: "<= 40.00%",
          actual: impliedRdInt,
          variance: impliedRdInt - 0.4,
          unit: "PERCENT",
          status: "WARNING",
          detail: `R&D intensity is ${fmtPct(impliedRdInt)} of revenue (> 40% commercial biopharma threshold) — review late-stage clinical trial burn and ASC 730 expensing.`,
          refs: dedupRefs([rd.ref, rdRevSlot.ref, rdInt.ref].filter((r): r is PharmaCellRef => Boolean(r))),
        });
      } else if (
        impliedRdInt === undefined &&
        annRd !== undefined &&
        annBurnForRd !== undefined &&
        annRd / annBurnForRd > 0.75 &&
        !rd.err &&
        !burn.err
      ) {
        const rdBurnRatio = annRd / annBurnForRd;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "PHARMA_RD_INTENSITY_WATCH",
          label: `Clinical-Stage R&D Burn Concentration Watch (${period})`,
          expected: "<= 75.00% of burn",
          actual: rdBurnRatio,
          variance: rdBurnRatio - 0.75,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Pre-revenue clinical R&D expense represents ${fmtPct(rdBurnRatio)} of annualized operating cash burn (> 75% threshold) — high clinical trial burn concentration.`,
          refs: dedupRefs([rd.ref, burn.ref].filter((r): r is PharmaCellRef => Boolean(r))),
        });
      }

      const periodMoneyTol = moneyTol(
        Math.max(grossSales.value ?? 0, netSales.value ?? 0, totRev.value ?? 0, effLiquidity ?? 0, 1),
        sheetMoneyScale,
      );

      schedule.push({
        sheet: sheet.name,
        period,
        periodColIdx: pc.colIdx,
        currency: sheetCcy,
        annualizationFactor: annFactor,
        burnAnnualizationFactor: burnAnnFactor,
        moneyTol: periodMoneyTol,
        grossProductSales: grossSales.value,
        gtnRebates: rebates.value !== undefined ? rebates.value * gtnSignMult : undefined,
        gtnChargebacks: chargebacks.value !== undefined ? chargebacks.value * gtnSignMult : undefined,
        gtnDiscountsOther: discOther.value !== undefined ? discOther.value * gtnSignMult : undefined,
        totalGtnDeductions: effGtnDed,
        netProductSales: netSales.value,
        gtnDiscountRatePct: impliedGtnRate,
        collaborationRevenue: collab.value,
        royaltyRevenue: royalty.value,
        totalRevenue: totRev.value,
        partnerNetSales: partnerSales.value,
        royaltyRatePct: royaltyRate.value,
        cogs: cogs.value !== undefined ? Math.abs(cogs.value) : undefined,
        grossMarginPct: gm.value,
        rdExpense: rdMagVal,
        rdIntensityPct: impliedRdInt,
        phase1PosPct: get("PHASE1_POS").value,
        phase12PosPct: get("PHASE1_2_POS").value,
        phase2PosPct: get("PHASE2_POS").value,
        phase23PosPct: get("PHASE2_3_POS").value,
        phase3PosPct: get("PHASE3_POS").value,
        approvalPosPct: get("APPROVAL_POS").value,
        cumulativePosPct: effPos,
        unadjustedPeakSales: unadjPeak.value,
        riskAdjustedPeakSales: riskPeak.value,
        unriskedNpv: unriskedNpv.value,
        riskAdjustedRdCost: riskRdCost.value !== undefined ? Math.abs(riskRdCost.value) : undefined,
        pipelineRnpv: rnpv.value,
        loeRevenue: loeRev.value,
        patentCliffExposurePct: impliedCliffPct,
        cashAndEquivalents: cashEq.value,
        marketableSecurities: mktSec.value,
        totalCashLiquidity: effLiquidity,
        operatingCashBurn: burnMag,
        cashRunwayYears: impliedRunwayYears,
        cashRunwayUnit: runway.runwayUnit ?? "YEARS",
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
  const latestWithCcy = <T>(getter: (s: PharmaPeriodSchedule) => T | undefined): { value?: T; currency?: string } => {
    for (let i = orderedSched.length - 1; i >= 0; i--) {
      const s = orderedSched[i]!;
      const v = getter(s);
      if (v !== undefined) return { value: v, currency: s.currency };
    }
    return {};
  };

  const standardLabel = hasIfrsSignals
    ? "IAS 38 / IFRS 15 / EMA Pharma & Biotech Economics"
    : hasGtnSignals && hasPipelineSignals
      ? "ASC 730 / ASC 606 / FDA Pharma GTN & Clinical rNPV"
      : hasPipelineSignals
        ? "ASC 730 / FDA Clinical Pipeline & rNPV Economics"
        : "ASC 730 / ASC 606 Pharma, Biotech & MedTech Economics";

  const latestNet = latestWithCcy((s) => s.netProductSales);
  const latestTotRev = latestWithCcy((s) => s.totalRevenue);
  const latestRnpv = latestWithCcy((s) => s.pipelineRnpv);

  const metrics: PharmaAuditMetrics = {
    standardLabel,
    periodCount: schedule.length,
    latestPeriod: orderedSched[orderedSched.length - 1]?.period,
    latestNetProductSales: latestNet.value,
    latestNetProductSalesCurrency: latestNet.currency,
    latestTotalRevenue: latestTotRev.value,
    latestTotalRevenueCurrency: latestTotRev.currency,
    latestGtnDiscountRatePct: latestWithCcy((s) => s.gtnDiscountRatePct).value,
    latestRdIntensityPct: latestWithCcy((s) => s.rdIntensityPct).value,
    latestCumulativePosPct: latestWithCcy((s) => s.cumulativePosPct).value,
    latestPipelineRnpv: latestRnpv.value,
    latestPipelineRnpvCurrency: latestRnpv.currency,
    latestPatentCliffExposurePct: latestWithCcy((s) => s.patentCliffExposurePct).value,
    latestCashRunwayYears: latestWithCcy((s) => s.cashRunwayYears).value,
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

/** RT59-14: Strict Markdown table/HTML cell sanitizer (matches dealRoom mdCell). */
function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`");
}

export function buildPharmaPipelineAuditMemoMarkdown(
  report: PharmaAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Pharma, Biotech & MedTech R&D Pipeline, GTN & rNPV Audit Memo");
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
  if (report.metrics.latestNetProductSales !== undefined) {
    lines.push(
      `- **Latest Net Product Sales:** ${formatPharmaMoney(report.metrics.latestNetProductSales, report.metrics.latestNetProductSalesCurrency ?? report.currency)}${report.metrics.latestPeriod ? ` (${mdCell(report.metrics.latestPeriod)})` : ""}`,
    );
  }
  if (report.metrics.latestTotalRevenue !== undefined) {
    lines.push(
      `- **Latest Total Revenue:** ${formatPharmaMoney(report.metrics.latestTotalRevenue, report.metrics.latestTotalRevenueCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestGtnDiscountRatePct !== undefined) {
    lines.push(`- **Gross-to-Net (GTN) Discount Rate:** ${fmtPct(report.metrics.latestGtnDiscountRatePct)}`);
  }
  if (report.metrics.latestRdIntensityPct !== undefined) {
    lines.push(`- **R&D Intensity:** ${fmtPct(report.metrics.latestRdIntensityPct)}`);
  }
  if (report.metrics.latestCumulativePosPct !== undefined) {
    lines.push(`- **Cumulative Clinical PoS (LOA):** ${fmtPct(report.metrics.latestCumulativePosPct)}`);
  }
  if (report.metrics.latestPipelineRnpv !== undefined) {
    lines.push(
      `- **Pipeline rNPV:** ${formatPharmaMoney(report.metrics.latestPipelineRnpv, report.metrics.latestPipelineRnpvCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestPatentCliffExposurePct !== undefined) {
    lines.push(`- **Patent Cliff / LOE Exposure:** ${fmtPct(report.metrics.latestPatentCliffExposurePct)}`);
  }
  if (report.metrics.latestCashRunwayYears !== undefined) {
    lines.push(
      `- **Clinical Cash Runway:** ${report.metrics.latestCashRunwayYears.toFixed(2)} years (${(report.metrics.latestCashRunwayYears * 12).toFixed(1)} months)`,
    );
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
  const fmtVal = (v: number | string, u: PharmaAuditCheck["unit"], ccy: string): string => {
    if (typeof v === "string") return mdCell(v);
    if (u === "CURRENCY") return formatPharmaMoney(v, ccy);
    if (u === "PERCENT") return fmtPct(v);
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    if (u === "QUARTERS") return `${v.toFixed(2)} qtrs`;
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
