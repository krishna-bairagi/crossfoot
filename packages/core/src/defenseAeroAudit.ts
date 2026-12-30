/**
 * Crossfoot v7.2.0 — Commercial Engine #50 (HISTORIC 50-PILLAR MILESTONE!):
 * Institutional Defense, Aerospace & Government Contracting Economics Audit Engine!
 *
 * Audits prime defense contractors, aerospace OEMs & federal gov-tech models
 * (Lockheed Martin, RTX, Northrop Grumman, General Dynamics, BAE Systems,
 * Boeing Defense, L3Harris, Huntington Ingalls, Leidos, Palantir Gov):
 *  1. Total Backlog Bridge: Funded Backlog + Unfunded Backlog = Total Backlog
 *  2. Total Backlog Rollforward: Beg Backlog + New Orders (Bookings) − Revenue (+ Adj/FX) = End Backlog
 *  3. Chronological Contiguous Backlog Carryforward (FY→FY, Q→Q, H→H; SEC 10-K reverse-chron safe)
 *  4. Book-to-Bill Ratio: New Orders / Revenue = Book-to-Bill (x)
 *  5. Backlog-to-Revenue Coverage (Years): Total Ending Backlog / Annualized Revenue
 *  6. Funded Backlog Share %: Funded Backlog / Total Backlog
 *  7. Government Contract Mix Sum = 100%: Fixed-Price (FFP) % + Cost-Plus (CP) % + T&M % = 100%
 *  8. ASC 606-10-25-27 Cost-to-Cost % Complete: Cumulative Costs Incurred / Total EAC Cost = % Complete
 *  9. ASC 606 Cost-to-Cost Cumulative Revenue: Total Contract Value × % Complete = Cumulative Revenue
 * 10. Program EAC Margin %: (Total Contract Value − Total EAC Cost) / Total Contract Value
 * 11. ASC 605-35 / ASC 606 Forward-Loss Reserve Proof: when EAC Cost > Contract Value
 * 12. Defense / Segment Operating Margin Proof: Operating Income / Revenue
 * 13. Free Cash Flow Bridge Proof: Operating Cash Flow − CapEx = Free Cash Flow
 * 14. Free Cash Flow Conversion Proof: Free Cash Flow / Net Income
 *  + 5 Independent AMBER Institutional Defense / Aerospace Risk Watches:
 *     - DEF_BTB_CONTRACTION_WATCH (Book-to-Bill < 1.00x — backlog burn / contract runoff)
 *     - DEF_UNFUNDED_HEAVY_WATCH (Funded Backlog Share < 50% — Continuing Resolution / appropriation risk)
 *     - DEF_FFP_RISK_WATCH (Fixed-Price FFP Mix > 60% — inflation / cost-overrun margin squeeze)
 *     - DEF_EAC_LOSS_WATCH (Program EAC Margin < 0% — forward-loss contract alert)
 *     - DEF_LOW_FCF_CONV_WATCH (FCF Conversion < 80% — unbilled milestone receivable working-capital trap)
 */

import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxWorkbookModel } from "./types.ts";

export interface DefenseCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type DefenseAccountKey =
  | "DEF_BACKLOG_BRIDGE_PROOF"
  | "DEF_BACKLOG_ROLL_PROOF"
  | "DEF_BACKLOG_CARRY_PROOF"
  | "DEF_BOOK_TO_BILL_PROOF"
  | "DEF_BACKLOG_COV_PROOF"
  | "DEF_FUNDED_RATIO_PROOF"
  | "DEF_CONTRACT_MIX_PROOF"
  | "DEF_EAC_PCT_COMPLETE_PROOF"
  | "DEF_EAC_CUM_REV_PROOF"
  | "DEF_EAC_MARGIN_PROOF"
  | "DEF_FWD_LOSS_PROOF"
  | "DEF_SEG_OP_MARGIN_PROOF"
  | "DEF_FCF_BRIDGE_PROOF"
  | "DEF_FCF_CONV_PROOF"
  | "DEF_BTB_CONTRACTION_WATCH"
  | "DEF_UNFUNDED_HEAVY_WATCH"
  | "DEF_FFP_RISK_WATCH"
  | "DEF_EAC_LOSS_WATCH"
  | "DEF_LOW_FCF_CONV_WATCH"
  | "BEG_BACKLOG_ERR"
  | "NEW_ORDERS_ERR"
  | "BACKLOG_ADJ_ERR"
  | "FUNDED_BACKLOG_ERR"
  | "UNFUNDED_BACKLOG_ERR"
  | "TOTAL_BACKLOG_ERR"
  | "REVENUE_ERR"
  | "BOOK_TO_BILL_ERR"
  | "BACKLOG_COV_ERR"
  | "FUNDED_SHARE_ERR"
  | "FFP_MIX_ERR"
  | "COST_PLUS_MIX_ERR"
  | "TM_MIX_ERR"
  | "CONTRACT_VALUE_ERR"
  | "CUM_COSTS_ERR"
  | "TOTAL_EAC_COST_ERR"
  | "PCT_COMPLETE_ERR"
  | "CUM_REV_REC_ERR"
  | "EAC_MARGIN_ERR"
  | "FWD_LOSS_RES_ERR"
  | "OP_INCOME_ERR"
  | "OP_MARGIN_ERR"
  | "OCF_ERR"
  | "CAPEX_ERR"
  | "FCF_ERR"
  | "NET_INCOME_ERR"
  | "FCF_CONV_ERR";

export interface DefenseAuditCheck {
  id: string;
  sheet: string;
  period: string;
  priorPeriod?: string;
  periodColIdx: number;
  currency: string;
  accountKey: DefenseAccountKey;
  label: string;
  expected: number | string;
  actual: number | string;
  variance: number;
  unit: "CURRENCY" | "PERCENT" | "RATIO_X" | "YEARS" | "TEXT";
  status: "PASS" | "WARNING" | "FAIL";
  detail: string;
  refs: DefenseCellRef[];
}

export interface DefensePeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  granularity: "ANNUAL" | "QUARTERLY" | "HALF" | "NINE_M";
  annualizationFactor: number;
  moneyTol: number;
  begBacklog?: number;
  newOrders?: number;
  backlogAdj?: number;
  fundedBacklog?: number;
  unfundedBacklog?: number;
  totalBacklog?: number;
  revenue?: number;
  bookToBill?: number;
  backlogCoverageYrs?: number;
  fundedSharePct?: number;
  ffpMixPct?: number;
  costPlusMixPct?: number;
  tmMixPct?: number;
  contractValue?: number;
  cumCostsIncurred?: number;
  totalEacCost?: number;
  pctComplete?: number;
  cumRevRecognized?: number;
  eacMarginPct?: number;
  fwdLossReserve?: number;
  opIncome?: number;
  opMarginPct?: number;
  ocf?: number;
  capex?: number;
  fcf?: number;
  netIncome?: number;
  fcfConversionPct?: number;
}

export interface DefenseAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestTotalBacklog?: number;
  latestTotalBacklogCurrency?: string;
  latestFundedSharePct?: number;
  latestBookToBill?: number;
  latestBacklogCoverageYrs?: number;
  latestFfpMixPct?: number;
  latestEacMarginPct?: number;
  latestOpMarginPct?: number;
  latestFcfConversionPct?: number;
}

export interface DefenseAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  currency: string;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: DefenseAuditMetrics;
  schedule: DefensePeriodSchedule[];
  checks: DefenseAuditCheck[];
  warnings: string[];
}

export interface DefenseAuditOptions {
  currency?: string;
  materiality?: number;
}

const EXCEL_ERR_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|UNKNOWN!)$/i;

export function formatDefenseMoney(v: number, ccy = "USD"): string {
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

function inferCurrencyFromText(text: string): string | undefined {
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(text)) return "CNY";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bKRW\b|₩/.test(text)) return "KRW";
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCHF\b/i.test(text)) return "CHF";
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

const CCY_TOK = "(?:(?:US|HK|NZ|MX|C|A|R|S)\\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|SEK|NOK|HKD|NZD|MXN|SGD|BRL|CAD|AUD|INR)";

function inferMoneyScaleFromText(text: string): number | undefined {
  if (
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(?:actual|exact|unscaled|ones)\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s+in\\s+(?:actual|exact|unscaled|ones)\\b`, "i").test(text)
  ) {
    return 1;
  }
  if (
    /\bin\s+billions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?billions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:billions?|B)\\s*\\)`, "i").test(text) ||
    /\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|CAD|AUD|INR)\s+B\b/i.test(text)
  ) {
    return 1e9;
  }
  if (
    /\bin\s+millions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?millions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:millions?|M|MM)\\s*\\)`, "i").test(text) ||
    /\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|CAD|AUD|INR)\s+M\b/i.test(text)
  ) {
    return 1e6;
  }
  if (
    /\bin\s+thousands?\b|\b000s?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?thousands?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:thousands?|K)\\s*\\)`, "i").test(text) ||
    /\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|CAD|AUD|INR)\s+K\b/i.test(text)
  ) {
    return 1e3;
  }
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
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|SEK|NOK|CAD|AUD|INR)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/(?:\s|(?<=\d))(?:years?|yrs?|yr|x)\b/gi, "")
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
    return { value: v, explicitCcy, hadPercentSign, hasInlineSuffix };
  }
  return { value: undefined };
}

function normalizeRateValue(
  raw: number,
  cell: XlsxCellModel | undefined,
  hadPercentSign?: boolean,
  minDecimal = -1,
  maxDecimal = 1,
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

function inferPeriodMeta(period: string): {
  granularity: "ANNUAL" | "QUARTERLY" | "HALF" | "NINE_M";
  annualizationFactor: number;
  ordinal?: number;
  ambiguousYtd?: boolean;
} {
  const p = period.trim();
  const yrM = p.match(/(?:19|20)\d{2}/);
  let yr = yrM ? Number(yrM[0]) : 0;
  if (!yr) {
    const sm = p.match(/(?:FY|Q[1-4]|[1-4]Q|H[12]|[12]H|3M|6M|9M|LTM|TTM)\s*(?:FY\s*)?['’]?(\d{2})(?!\d)/i);
    if (sm) yr = 2000 + Number(sm[1]);
  }
  if (/(?:Nine\s+Months?\s+Ended|\b9M(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|\bYTD\s*Q3\b|\bQ3\s*(?:20)?\d{2}\s*YTD\b)/i.test(p)) {
    return { granularity: "NINE_M", annualizationFactor: 12 / 9, ordinal: undefined };
  }
  if (/(?:Six\s+Months?\s+Ended|\b6M(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|\b(?:H[12]|[12]H)(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:H[12]|[12]H)\b|\bYTD\s*Q2\b|\bQ2\s*(?:20)?\d{2}\s*YTD\b)/i.test(p)) {
    let halfNum: number | undefined;
    if (/\b(?:H1|1H|6M|YTD\s*Q2|Q2\s*(?:20)?\d{2}\s*YTD|Six\s+Months?\s+Ended)\b/i.test(p)) halfNum = 1;
    else if (/\b(?:H2|2H)\b/i.test(p)) halfNum = 2;
    return {
      granularity: "HALF",
      annualizationFactor: 2,
      ordinal: yr && halfNum ? yr * 2 + (halfNum - 1) : undefined,
    };
  }
  if (
    /\bYTD\s*Q1\b|\bQ1\s*(?:20)?\d{2}\s*YTD\b/i.test(p) ||
    (!(/\bYTD\b/i.test(p)) &&
      /(?:Three\s+Months?\s+Ended|\b3M(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|\b(?:Q[1-4]|[1-4]Q)(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q[1-4]|[1-4]Q)\b)/i.test(
        p,
      ))
  ) {
    const qM = p.match(/(?:Q([1-4])|([1-4])Q)/i);
    const qNum = qM ? Number(qM[1] ?? qM[2]) : undefined;
    return {
      granularity: "QUARTERLY",
      annualizationFactor: 4,
      ordinal: yr && qNum ? yr * 4 + (qNum - 1) : undefined,
    };
  }
  const isTrailing = /\b(?:LTM|TTM)\b/i.test(p);
  const ambiguousYtd = /\bYTD\b/i.test(p) && !/\b(?:Q4|4Q|12M|FY)\b/i.test(p);
  return {
    granularity: "ANNUAL",
    annualizationFactor: 1,
    ordinal: yr && !ambiguousYtd && !isTrailing ? yr : undefined,
    ambiguousYtd,
  };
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
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q2|2Q|H1|1H)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q2|2Q|H1|1H)\b|\b6M(?:\b|\s*(?:FY\s*)?['’]?\d{2,4})|\bJune\b)/i.test(
      period,
    )
  ) {
    sub = 6;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q3|3Q|9M)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q3|3Q)\b|\bSeptember\b)/i.test(
      period,
    )
  ) {
    sub = 9;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q4|4Q)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q4|4Q)\b)/i.test(
      period,
    )
  ) {
    sub = 11.2;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:H2|2H)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:H2|2H)\b)/i.test(
      period,
    )
  ) {
    sub = 11.5;
  } else if (/\b(?:LTM|TTM)\b/i.test(period)) {
    sub = 12.2;
  }
  return yr * 100 + sub + idx * 0.001;
}

type DefKey =
  | "BEG_BACKLOG"
  | "NEW_ORDERS"
  | "BACKLOG_ADJ"
  | "FUNDED_BACKLOG"
  | "UNFUNDED_BACKLOG"
  | "TOTAL_BACKLOG"
  | "REVENUE"
  | "BOOK_TO_BILL"
  | "BACKLOG_COV"
  | "FUNDED_SHARE"
  | "FFP_MIX"
  | "COST_PLUS_MIX"
  | "TM_MIX"
  | "CONTRACT_VALUE"
  | "CUM_COSTS"
  | "TOTAL_EAC_COST"
  | "PCT_COMPLETE"
  | "CUM_REV_REC"
  | "EAC_MARGIN"
  | "FWD_LOSS_RES"
  | "OP_INCOME"
  | "OP_MARGIN"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "NET_INCOME"
  | "FCF_CONV";

interface ClassifiedDefRow {
  key: DefKey;
  priority: number;
}

function classifyDefenseRow(labelRaw: string): ClassifiedDefRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;
  const lClean = l
    .replace(
      /\(\s*(?:(?:(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|CAD|AUD|INR)\s*(?:in\s+(?:billions?|millions?|thousands?|actual)|[BMK])?|in\s+(?:billions?|millions?|thousands?|actual)|000s?|actual|exact|unscaled|%|x|yrs?|years?|ratio)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  if (/\b(?:guidance|consensus|budget|forecast\s+range|benchmark|target\s+range|note\s+\d|yoy\s+change|bps|basis\s+points?|variance|delta\s+vs)\b/i.test(l)) {
    return null;
  }

  const isTotal = /\b(?:total|consolidated|combined|company-?wide|defense\s+total)\b/i.test(l);
  const isSegment = /\b(?:aeronautics\s+only|missiles\s+only|space\s+only|rotary\s+only|commercial\s+only)\b/i.test(l);
  const isAdjusted = /\b(?:adjusted|non[- ]gaap|normalized|pro[- ]forma)\b/i.test(l);
  const prio = isAdjusted || isSegment ? 1 : isTotal ? 3 : 2;
  const hasMoneyMarker = new RegExp(`\\(\\s*${CCY_TOK}|\\bin\\s+(?:millions?|billions?|thousands?)\\b`, "i").test(l);
  const hasPctMarker = /\(\s*%\s*\)|%/.test(l);

  // 1. Backlog Bridge, Rollforward & Coverage
  if (
    (/\b(?:funded\s+backlog\s+(?:%|share|ratio|pct)|%\s+funded\s+backlog|funded\s+ratio)\b/i.test(lClean) ||
      (hasPctMarker && /\bfunded\s+(?:contract\s+)?backlog\b/i.test(lClean) && !/\bunfunded\b/i.test(lClean))) &&
    !hasMoneyMarker
  ) {
    return { key: "FUNDED_SHARE", priority: prio };
  }
  if (/\b(?:backlog[- ]to[- ]revenue|backlog\s+coverage|backlog\s+years|years\s+of\s+backlog)\b/i.test(lClean)) {
    return { key: "BACKLOG_COV", priority: prio };
  }
  if (/\b(?:book[- ]to[- ]bill(?:\s+ratio)?)\b/i.test(lClean)) {
    return { key: "BOOK_TO_BILL", priority: prio };
  }
  if (/\b(?:beginning|opening)\s+(?:total\s+)?(?:contract\s+|defense\s+)?backlog\b/i.test(lClean) && !/\b(?:funded|unfunded|coverage|years|%|ratio)\b/i.test(l)) {
    return { key: "BEG_BACKLOG", priority: prio };
  }
  if (/\b(?:total\s+)?funded\s+(?:and|&)\s+unfunded\s+(?:contract\s+)?backlog\b/i.test(lClean) && !/\b(?:%|share|ratio|coverage|years)\b/i.test(l)) {
    return { key: "TOTAL_BACKLOG", priority: Math.max(prio, 2) };
  }
  if (/\b(?:unfunded\s+(?:contract\s+)?backlog|unfunded\s+orders?)\b/i.test(lClean) && !/\b(?:%|share|ratio|funded\s+(?:and|&)\s+unfunded)\b/i.test(l)) {
    return { key: "UNFUNDED_BACKLOG", priority: prio };
  }
  if (/\b(?:funded\s+(?:contract\s+)?backlog|funded\s+orders?)\b/i.test(lClean) && !/\b(?:unfunded|%|share|ratio)\b/i.test(l) && !hasPctMarker) {
    return { key: "FUNDED_BACKLOG", priority: prio };
  }
  if (
    /\b(?:(?:ending|closing)\s+(?:total\s+)?(?:contract\s+|defense\s+)?backlog|total\s+(?:ending\s+|closing\s+)?(?:contract\s+|defense\s+)?backlog|order\s+backlog)\b/i.test(
      lClean,
    ) &&
    !/\b(?:beginning|opening|funded|unfunded|coverage|years|%|ratio|adjustment|fx|commercial\s+order)\b/i.test(l)
  ) {
    return { key: "TOTAL_BACKLOG", priority: prio };
  }
  if (/\b(?:backlog\s+(?:fx|foreign\s+exchange|adjustments?|acquisitions?|cancellations?|revaluations?)|fx\s+and\s+other\s+backlog\s+adjustments?)\b/i.test(lClean)) {
    return { key: "BACKLOG_ADJ", priority: prio };
  }
  if (/\b(?:new\s+(?:contract\s+)?(?:orders?|awards?)|net\s+(?:orders?|bookings?)|defense\s+(?:orders?|bookings?)|contract\s+awards?|bookings?)\b/i.test(lClean) && !/\b(?:backlog|book[- ]to[- ]bill|%|ratio)\b/i.test(l)) {
    return { key: "NEW_ORDERS", priority: prio };
  }

  // 2. Government Contract Mix (FFP / Cost-Plus / T&M)
  if (
    (/\b(?:fixed[- ]price|ffp|firm[- ]fixed[- ]price)(?:\s*\([^)]+\))?\s+(?:contract\s+)?(?:mix|share|%|pct|percentage|revenue\s+%)\b/i.test(lClean) ||
      (hasPctMarker && /\b(?:fixed[- ]price|ffp|firm[- ]fixed[- ]price)\b/i.test(lClean))) &&
    !hasMoneyMarker
  ) {
    return { key: "FFP_MIX", priority: prio };
  }
  if (
    (/\b(?:cost[- ]plus|cost[- ]reimbursable|cpff|cpif|cpaf)(?:\s*\([^)]+\))?\s+(?:contract\s+)?(?:mix|share|%|pct|percentage|revenue\s+%)\b/i.test(lClean) ||
      (hasPctMarker && /\b(?:cost[- ]plus|cost[- ]reimbursable|cpff|cpif|cpaf)\b/i.test(lClean))) &&
    !hasMoneyMarker
  ) {
    return { key: "COST_PLUS_MIX", priority: prio };
  }
  if (
    (/\b(?:time\s*(?:&|and)\s*materials?|t&m|t\s*&\s*m)(?:\s*\([^)]+\))?\s+(?:contract\s+)?(?:mix|share|%|pct|percentage|revenue\s+%)\b/i.test(lClean) ||
      (hasPctMarker && /\b(?:time\s*(?:&|and)\s*materials?|t&m|t\s*&\s*m)\b/i.test(lClean))) &&
    !hasMoneyMarker
  ) {
    return { key: "TM_MIX", priority: prio };
  }

  // 3. Program EAC / ASC 606 Cost-to-Cost % Complete & Forward-Loss Reserve
  if (/\b(?:total\s+(?:estimated\s+)?contract\s+value|program\s+contract\s+value|total\s+contract\s+price|eac\s+contract\s+value)\b/i.test(lClean) && !/\b(?:%|margin|cost|complete)\b/i.test(l)) {
    return { key: "CONTRACT_VALUE", priority: prio };
  }
  if (/\b(?:cumulative\s+(?:contract\s+)?costs?\s+incurred|costs?\s+incurred\s+to\s+date|program\s+costs?\s+incurred)\b/i.test(lClean) && !/\b(?:%|complete|eac|total\s+estimated)\b/i.test(l)) {
    return { key: "CUM_COSTS", priority: prio };
  }
  if (/\b(?:total\s+(?:estimated\s+)?(?:eac\s+)?costs?\s+at\s+completion|total\s+(?:estimated\s+)?eac\s+costs?|estimated\s+total\s+(?:contract\s+|eac\s+)?costs?|eac\s+total\s+costs?)\b/i.test(lClean) && !/\b(?:%|margin|complete|incurred)\b/i.test(l)) {
    return { key: "TOTAL_EAC_COST", priority: prio };
  }
  if (/\b(?:(?:program\s+|eac\s+)?(?:percent|%|pct)\s+complete|percentage\s+of\s+completion|cost[- ]to[- ]cost\s+%\s+complete)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "PCT_COMPLETE", priority: prio };
  }
  if (/\b(?:cumulative\s+(?:program\s+|contract\s+)?revenues?\s+recognized|program\s+revenues?\s+recognized\s+to\s+date|eac\s+cumulative\s+revenues?)\b/i.test(lClean) && !/\b(?:%|margin)\b/i.test(l)) {
    return { key: "CUM_REV_REC", priority: prio };
  }
  if (/\b(?:(?:program\s+|contract\s+)?eac\s+(?:profit\s+)?margin|estimated\s+at\s+completion\s+margin|program\s+gross\s+margin)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "EAC_MARGIN", priority: prio };
  }
  if (/\b(?:forward[- ]loss\s+(?:reserve|provision|accrual)|reach[- ]forward\s+loss\s+(?:reserve|provision)|contract\s+loss\s+reserve)\b/i.test(lClean) && !/\b(?:%|margin)\b/i.test(l)) {
    return { key: "FWD_LOSS_RES", priority: prio };
  }

  // 4. Revenue, Segment Operating Margin & FCF Conversion
  if (/\b(?:(?:defense|segment|aerospace|program|consolidated|total)\s+operating\s+margin|operating\s+margin)\b/i.test(lClean) && !/\b(?:eac|gross|ebitda)\b/i.test(l) && !hasMoneyMarker) {
    return { key: "OP_MARGIN", priority: prio };
  }
  if (
    (/\b(?:(?:defense|segment|aerospace|consolidated|total)\s+operating\s+(?:income|profit)|segment\s+operating\s+earnings)\b/i.test(lClean) ||
      /^(?:operating\s+(?:income|profit)|ebit)$/i.test(lClean)) &&
    !/\b(?:%|margin|cash\s+flow)\b/i.test(l)
  ) {
    const opPrio = /^(?:operating\s+(?:income|profit)|ebit)$/i.test(lClean) ? 1 : prio;
    return { key: "OP_INCOME", priority: opPrio };
  }
  if (/\b(?:fcf\s+conversion(?:\s+ratio|\s+%)?|free\s+cash\s+flow\s+conversion(?:\s+ratio|\s+%)?)\b/i.test(lClean) && !hasMoneyMarker) {
    return { key: "FCF_CONV", priority: prio };
  }
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operating\s+activities|ocf)\b/i.test(lClean) && !/\b(?:%|margin|free|conversion)\b/i.test(l)) {
    return { key: "OCF", priority: prio };
  }
  if (/\b(?:capital\s+expenditures?|capex|additions?\s+to\s+pp&e)\b/i.test(lClean) && !/\b(?:%|intensity|ratio)\b/i.test(l)) {
    return { key: "CAPEX", priority: prio };
  }
  if (/\b(?:free\s+cash\s+flow|fcf)\b/i.test(lClean) && !/\b(?:%|conversion|margin|yield)\b/i.test(l)) {
    return { key: "FCF", priority: prio };
  }
  if (/\b(?:net\s+(?:income|earnings)|gaap\s+net\s+income)\b/i.test(lClean) && !/\b(?:%|margin|per\s+share|diluted)\b/i.test(l)) {
    return { key: "NET_INCOME", priority: prio };
  }
  if (
    (/\b(?:(?:defense|aerospace|segment|consolidated|total|net)\s+(?:revenues?|sales)|net\s+sales)\b/i.test(lClean) ||
      /^(?:revenues?|sales)$/i.test(lClean)) &&
    !/\b(?:%|margin|backlog|cumulative|recognized|mix|per\s+|cost|deferred|fixed[- ]price|ffp|cost[- ]plus|t&m)\b/i.test(l)
  ) {
    const revPrio = /^(?:revenues?|sales)$/i.test(lClean) ? 1 : prio;
    return { key: "REVENUE", priority: revPrio };
  }

  return null;
}

const STRONG_DEFENSE_ANCHOR_KEYS = new Set<DefKey>([
  "FUNDED_BACKLOG",
  "UNFUNDED_BACKLOG",
  "FUNDED_SHARE",
  "FFP_MIX",
  "COST_PLUS_MIX",
  "TM_MIX",
  "EAC_MARGIN",
  "FWD_LOSS_RES",
]);

function dedupRefs(refs: DefenseCellRef[]): DefenseCellRef[] {
  const seen = new Set<string>();
  const out: DefenseCellRef[] = [];
  for (const r of refs) {
    const k = `${r.sheet}!${r.address}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(r);
    }
  }
  return out;
}

export function runDefenseAeroAudit(
  input: { pdfModel?: PdfExtractionResult; xlsxModel?: XlsxWorkbookModel },
  options?: DefenseAuditOptions,
): DefenseAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: DefenseAuditCheck[] = [];
  const schedule: DefensePeriodSchedule[] = [];

  const emptyMetrics: DefenseAuditMetrics = {
    standardLabel: "FAR / CAS / ASC 606-10-25-27 Defense, Aerospace & Gov Contracting",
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
  const nextId = () => `DEF-${checkIdx++}`;
  const detectedCurrencies = new Set<string>();
  let hasEacSignals = false;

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

    const isNonDefenseBanner =
      /\b(?:reit|nareit|epra|same-?store\s+noi|basel\s+iii|cet1|airline|aviation|rasm|casm|telecom|arpu|revpar|usali|gmv|same-?store\s+sales|proved\s+reserves|smog|ferc|asc\s*980|rate\s+base|asc\s+944|ifrs\s+17|pharma(?:ceutical)?|biotech|rnpv|gross[- ]to[- ]net|semiconductor|foundry|wafer|\bpue\b|ai\s+data\s+center|automotive|electric\s+vehicle|gigafactory|zev\s+credits?|saas|software\s+as\s+a\s+service|construction|\bepc\b|civil\s+engineering|infrastructure)\b/i.test(
        bannerText,
      );
    const hasDefenseBannerAnchor =
      /\b(?:defense|defence|aerospace|gov(?:ernment)?\s+contract(?:ing|or)|gov\s*con|palantir|textron|lockheed|raytheon|\brtx\b|northrop|general\s+dynamics|bae\s+systems|l3harris|huntington\s+ingalls|leidos|boeing\s+defense|dod\b|pentagon|funded\s+backlog|far\s*\/\s*cas|\beac\b|a&d\b|prime\s+contractor)\b/i.test(
        bannerText,
      );

    const sheetCcy = options?.currency?.toUpperCase() ?? inferCurrencyFromText(bannerText) ?? "USD";
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;

    interface MappedRow {
      rowIdx: number;
      label: string;
      key: DefKey;
      priority: number;
      sectionMoneyScale?: number;
    }

    const mappedRows: MappedRow[] = [];
    const distinctKeys = new Set<DefKey>();
    const strongAnchorsFound = new Set<DefKey>();
    let hasCommercialOtherMix = false;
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
        const sm = inferMoneyScaleFromText(label);
        if (sm !== undefined) activeSectionMoneyScale = sm;
        else if (/\b(?:ratio|mix|operational|kpi|metrics?|percentage)\b/i.test(label)) activeSectionMoneyScale = undefined;
        continue;
      }

      if (/\b(?:commercial|other|international\s+commercial)\s+(?:contract\s+)?(?:mix|share|%|pct|percentage)\b/i.test(label) || (/\(\s*%\s*\)|%/.test(label) && /\b(?:commercial|other)\b/i.test(label))) {
        hasCommercialOtherMix = true;
      }

      const cls = classifyDefenseRow(label);
      if (!cls) continue;
      distinctKeys.add(cls.key);
      if (STRONG_DEFENSE_ANCHOR_KEYS.has(cls.key)) strongAnchorsFound.add(cls.key);
      mappedRows.push({
        rowIdx: r,
        label,
        key: cls.key,
        priority: cls.priority,
        sectionMoneyScale: activeSectionMoneyScale,
      });
    }

    if (distinctKeys.size < 2) continue;
    const hasFundedAndUnfunded = strongAnchorsFound.has("FUNDED_BACKLOG") && strongAnchorsFound.has("UNFUNDED_BACKLOG");
    const hasSpecificDefenseAnchor =
      hasDefenseBannerAnchor ||
      strongAnchorsFound.has("FUNDED_BACKLOG") ||
      strongAnchorsFound.has("UNFUNDED_BACKLOG") ||
      strongAnchorsFound.has("FUNDED_SHARE") ||
      strongAnchorsFound.has("FFP_MIX") ||
      strongAnchorsFound.has("COST_PLUS_MIX") ||
      strongAnchorsFound.has("TM_MIX") ||
      strongAnchorsFound.has("EAC_MARGIN") ||
      strongAnchorsFound.has("FWD_LOSS_RES");
    if (!hasSpecificDefenseAnchor) continue;
    if (isNonDefenseBanner && !hasDefenseBannerAnchor && !hasFundedAndUnfunded) continue;

    detectedCurrencies.add(sheetCcy);

    const bestRowByKey = new Map<DefKey, MappedRow>();
    for (const mr of mappedRows) {
      const prev = bestRowByKey.get(mr.key);
      if (!prev || mr.priority > prev.priority) bestRowByKey.set(mr.key, mr);
    }

    const RATE_KEYS = new Set<DefKey>([
      "FUNDED_SHARE",
      "FFP_MIX",
      "COST_PLUS_MIX",
      "TM_MIX",
      "PCT_COMPLETE",
      "EAC_MARGIN",
      "OP_MARGIN",
      "FCF_CONV",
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

    const prevEndBacklogByGran = new Map<string, { period: string; ordinal?: number; value: number; ref: DefenseCellRef }>();

    for (const pc of chronoPeriodCols) {
      const period = pc.period;
      const pMeta = inferPeriodMeta(period);
      if (pMeta.ambiguousYtd) {
        const msg = `${sheet.name} period "${period}" uses ambiguous bare YTD without quarter/month cutoff; assuming annualization factor 1.0.`;
        if (!warnings.includes(msg)) warnings.push(msg);
      }
      const annFactor = pMeta.annualizationFactor;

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
      // RT62-02: Majority voting per-column (fallback to sheet majority) so 1 whole-pct outlier never poisons decimal rates!
      const colUsesWholePct =
        wholePctVotes > 0 || decimalPctVotes > 0
          ? wholePctVotes > decimalPctVotes
          : sheetWholePctVotes > sheetDecimalPctVotes;

      interface ReadSlot {
        value?: number;
        ref?: DefenseCellRef;
        err?: string;
        localScale: number;
      }

      const slots = new Map<DefKey, ReadSlot>();

      const readKey = (
        key: DefKey,
        kind: "MONEY" | "RATE" | "SCALAR",
        opts?: { allowNeg?: boolean; minVal?: number; maxVal?: number },
      ): ReadSlot => {
        const mr = bestRowByKey.get(key);
        if (!mr) return { localScale: sheetMoneyScale };
        const rowCells = byRow.get(mr.rowIdx) ?? [];
        const cell = rowCells.find((c) => c.col === pc.colIdx);
        if (!cell) return { localScale: sheetMoneyScale };
        const ref: DefenseCellRef = { sheet: sheet.name, address: cell.address, label: mr.label };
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
            detail: `Cell ${sheet.name}!${cell.address} evaluates to Excel error ${err}; dependent Defense/Aero proofs halted.`,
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
              detail: `${mr.label} (${formatDefenseMoney(scaled, sheetCcy)}) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: scaled, ref, localScale };
        }

        if (kind === "RATE") {
          const minV = opts?.minVal ?? -1;
          const maxV = opts?.maxVal ?? 1;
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

        const minV = opts?.minVal ?? 0;
        const maxV = opts?.maxVal ?? 100;
        const scalarVal =
          key === "BOOK_TO_BILL" && (parsed.hadPercentSign || (cellHasRealPercentFmt(cell) && Math.abs(parsed.value) > 25))
            ? parsed.value / 100
            : parsed.value;
        if (scalarVal < minV || scalarVal > maxV) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: `${key}_ERR`,
            label: `${mr.label} Domain Violation (${period})`,
            expected: `${minV}..${maxV}`,
            actual: scalarVal,
            variance: scalarVal,
            unit: key === "BACKLOG_COV" ? "YEARS" : "RATIO_X",
            status: "FAIL",
            detail: `${mr.label} (${scalarVal}) falls outside valid range [${minV}, ${maxV}].`,
            refs: [ref],
          });
          return { ref, err: "DOMAIN_RANGE", localScale: 1 };
        }
        return { value: scalarVal, ref, localScale: 1 };
      };

      slots.set("BEG_BACKLOG", readKey("BEG_BACKLOG", "MONEY", { allowNeg: false }));
      slots.set("NEW_ORDERS", readKey("NEW_ORDERS", "MONEY", { allowNeg: true }));
      slots.set("BACKLOG_ADJ", readKey("BACKLOG_ADJ", "MONEY", { allowNeg: true }));
      slots.set("FUNDED_BACKLOG", readKey("FUNDED_BACKLOG", "MONEY", { allowNeg: false }));
      slots.set("UNFUNDED_BACKLOG", readKey("UNFUNDED_BACKLOG", "MONEY", { allowNeg: false }));
      slots.set("TOTAL_BACKLOG", readKey("TOTAL_BACKLOG", "MONEY", { allowNeg: false }));
      slots.set("REVENUE", readKey("REVENUE", "MONEY", { allowNeg: false }));
      slots.set("BOOK_TO_BILL", readKey("BOOK_TO_BILL", "SCALAR", { minVal: -5, maxVal: 25 }));
      slots.set("BACKLOG_COV", readKey("BACKLOG_COV", "SCALAR", { minVal: 0, maxVal: 50 }));
      slots.set("FUNDED_SHARE", readKey("FUNDED_SHARE", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("FFP_MIX", readKey("FFP_MIX", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("COST_PLUS_MIX", readKey("COST_PLUS_MIX", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("TM_MIX", readKey("TM_MIX", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("CONTRACT_VALUE", readKey("CONTRACT_VALUE", "MONEY", { allowNeg: false }));
      slots.set("CUM_COSTS", readKey("CUM_COSTS", "MONEY", { allowNeg: false }));
      slots.set("TOTAL_EAC_COST", readKey("TOTAL_EAC_COST", "MONEY", { allowNeg: false }));
      slots.set("PCT_COMPLETE", readKey("PCT_COMPLETE", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("CUM_REV_REC", readKey("CUM_REV_REC", "MONEY", { allowNeg: false }));
      slots.set("EAC_MARGIN", readKey("EAC_MARGIN", "RATE", { minVal: -2.0, maxVal: 1.0 }));
      slots.set("FWD_LOSS_RES", readKey("FWD_LOSS_RES", "MONEY", { allowNeg: false }));
      slots.set("OP_INCOME", readKey("OP_INCOME", "MONEY", { allowNeg: true }));
      slots.set("OP_MARGIN", readKey("OP_MARGIN", "RATE", { minVal: -2.0, maxVal: 1.0 }));
      slots.set("OCF", readKey("OCF", "MONEY", { allowNeg: true }));
      slots.set("CAPEX", readKey("CAPEX", "MONEY", { allowNeg: true }));
      slots.set("FCF", readKey("FCF", "MONEY", { allowNeg: true }));
      slots.set("NET_INCOME", readKey("NET_INCOME", "MONEY", { allowNeg: true }));
      slots.set("FCF_CONV", readKey("FCF_CONV", "RATE", { minVal: -5.0, maxVal: 5.0 }));

      const get = (k: DefKey) => slots.get(k)!;
      const moneyTol = (base: number, localScale: number): number => {
        if (options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0) {
          return Math.max(options.materiality, 1e-6 * Math.max(1, Math.abs(base)));
        }
        return Math.max(0.015 * localScale, 0.005 * Math.abs(base));
      };
      const pctTol = (expected: number): number => Math.max(0.0025, 0.005 * Math.abs(expected));

      const begBk = get("BEG_BACKLOG");
      const orders = get("NEW_ORDERS");
      const bkAdj = get("BACKLOG_ADJ");
      const funded = get("FUNDED_BACKLOG");
      const unfunded = get("UNFUNDED_BACKLOG");
      const totBk = get("TOTAL_BACKLOG");
      const rev = get("REVENUE");

      // Effective Total Backlog (reported or synthesized Funded + Unfunded)
      const effTotBkBlocked =
        totBk.err !== undefined || (totBk.value === undefined && (funded.err !== undefined || unfunded.err !== undefined));
      const effTotBkVal =
        totBk.value !== undefined
          ? totBk.value
          : funded.value !== undefined && unfunded.value !== undefined
            ? funded.value + unfunded.value
            : undefined;
      const effTotBkRefs =
        totBk.value !== undefined
          ? [totBk.ref!].filter(Boolean)
          : [funded.ref, unfunded.ref].filter((r): r is DefenseCellRef => Boolean(r));
      const effTotBkScale =
        totBk.value !== undefined ? totBk.localScale : Math.max(funded.localScale, unfunded.localScale);

      // 1. Funded + Unfunded = Total Backlog Bridge
      if (funded.value !== undefined && unfunded.value !== undefined && totBk.value !== undefined && !funded.err && !unfunded.err && !totBk.err) {
        const expTot = funded.value + unfunded.value;
        const variance = totBk.value - expTot;
        const tol = moneyTol(totBk.value, totBk.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_BACKLOG_BRIDGE_PROOF",
          label: `Funded + Unfunded Backlog Bridge (${period})`,
          expected: expTot,
          actual: totBk.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Funded (${formatDefenseMoney(funded.value, sheetCcy)}) + Unfunded (${formatDefenseMoney(unfunded.value, sheetCcy)}) = ${formatDefenseMoney(expTot, sheetCcy)} vs Total Backlog ${formatDefenseMoney(totBk.value, sheetCcy)}.`,
          refs: dedupRefs([funded.ref!, unfunded.ref!, totBk.ref!]),
        });
      }

      // 2. Total Backlog Rollforward: Beg Backlog + New Orders - Revenue (+ Adj) = Ending Backlog
      if (
        begBk.value !== undefined &&
        orders.value !== undefined &&
        rev.value !== undefined &&
        effTotBkVal !== undefined &&
        !begBk.err &&
        !orders.err &&
        !rev.err &&
        !bkAdj.err &&
        !effTotBkBlocked
      ) {
        const expEnd = begBk.value + orders.value - rev.value + (bkAdj.value ?? 0);
        const variance = effTotBkVal - expEnd;
        const tol = moneyTol(expEnd, effTotBkScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_BACKLOG_ROLL_PROOF",
          label: `Defense Contract Backlog Rollforward (${period})`,
          expected: expEnd,
          actual: effTotBkVal,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Beg Backlog (${formatDefenseMoney(begBk.value, sheetCcy)}) + New Orders (${formatDefenseMoney(orders.value, sheetCcy)}) − Revenue (${formatDefenseMoney(rev.value, sheetCcy)})${bkAdj.value ? ` + Adj (${formatDefenseMoney(bkAdj.value, sheetCcy)})` : ""} = ${formatDefenseMoney(expEnd, sheetCcy)} vs Ending Backlog ${formatDefenseMoney(effTotBkVal, sheetCcy)}.`,
          refs: dedupRefs([begBk.ref!, orders.ref!, rev.ref!, ...(bkAdj.ref ? [bkAdj.ref] : []), ...effTotBkRefs]),
        });
      }

      // 3. Contiguous Per-Granularity Backlog Carryforward Proof
      const prevEnd = prevEndBacklogByGran.get(pMeta.granularity);
      const isContiguous =
        prevEnd !== undefined &&
        prevEnd.ordinal !== undefined &&
        pMeta.ordinal !== undefined &&
        pMeta.ordinal === prevEnd.ordinal + 1;
      if (isContiguous && begBk.value !== undefined && !begBk.err) {
        const variance = begBk.value - prevEnd.value;
        const tol = moneyTol(prevEnd.value, begBk.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          priorPeriod: prevEnd.period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_BACKLOG_CARRY_PROOF",
          label: `Contract Backlog Carryforward (${prevEnd.period} → ${period})`,
          expected: prevEnd.value,
          actual: begBk.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Prior Ending Backlog (${prevEnd.period}: ${formatDefenseMoney(prevEnd.value, sheetCcy)}) vs Beginning Backlog (${period}: ${formatDefenseMoney(begBk.value, sheetCcy)}).`,
          refs: dedupRefs([prevEnd.ref, begBk.ref!]),
        });
      }
      if (effTotBkVal !== undefined && !effTotBkBlocked && effTotBkRefs[0] && pMeta.ordinal !== undefined) {
        prevEndBacklogByGran.set(pMeta.granularity, { period, ordinal: pMeta.ordinal, value: effTotBkVal, ref: effTotBkRefs[0] });
      } else {
        prevEndBacklogByGran.delete(pMeta.granularity);
      }

      // 4. Book-to-Bill Ratio Proof: New Orders / Revenue
      const btb = get("BOOK_TO_BILL");
      let btbProofFailed = false;
      if (btb.value !== undefined && orders.value !== undefined && rev.value !== undefined && rev.value > 0 && !btb.err && !orders.err && !rev.err) {
        const expBtb = orders.value / rev.value;
        const variance = btb.value - expBtb;
        const tol = Math.max(0.015, 0.01 * Math.abs(expBtb));
        const passed = Math.abs(variance) <= tol;
        if (!passed) btbProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_BOOK_TO_BILL_PROOF",
          label: `Book-to-Bill Ratio Proof (${period})`,
          expected: expBtb,
          actual: btb.value,
          variance,
          unit: "RATIO_X",
          status: passed ? "PASS" : "FAIL",
          detail: `New Orders (${formatDefenseMoney(orders.value, sheetCcy)}) / Revenue (${formatDefenseMoney(rev.value, sheetCcy)}) = ${expBtb.toFixed(2)}x vs reported ${btb.value.toFixed(2)}x.`,
          refs: dedupRefs([orders.ref!, rev.ref!, btb.ref!]),
        });
      }

      // 5. Backlog-to-Revenue Coverage (Years): Total Backlog / (Revenue * AnnFactor)
      const bkCov = get("BACKLOG_COV");
      let bkCovProofFailed = false;
      if (bkCov.value !== undefined && effTotBkVal !== undefined && rev.value !== undefined && rev.value > 0 && !bkCov.err && !effTotBkBlocked && !rev.err) {
        const expCov = effTotBkVal / (rev.value * annFactor);
        const variance = bkCov.value - expCov;
        const tol = Math.max(0.05, 0.015 * Math.abs(expCov));
        const passed = Math.abs(variance) <= tol;
        if (!passed) bkCovProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_BACKLOG_COV_PROOF",
          label: `Backlog-to-Revenue Coverage Proof (${period})`,
          expected: expCov,
          actual: bkCov.value,
          variance,
          unit: "YEARS",
          status: passed ? "PASS" : "FAIL",
          detail: `Total Backlog (${formatDefenseMoney(effTotBkVal, sheetCcy)}) / Annualized Revenue (${formatDefenseMoney(rev.value * annFactor, sheetCcy)}) = ${expCov.toFixed(2)} yrs vs reported ${bkCov.value.toFixed(2)} yrs.`,
          refs: dedupRefs([...effTotBkRefs, rev.ref!, bkCov.ref!]),
        });
      }

      // 6. Funded Backlog Share % Proof + Cross-Row Guard
      const fundedShare = get("FUNDED_SHARE");
      if (funded.value !== undefined && effTotBkVal !== undefined && effTotBkVal > 0 && !funded.err && !effTotBkBlocked && funded.value > effTotBkVal * 1.005) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "FUNDED_BACKLOG_ERR",
          label: `Funded Backlog Exceeds Total Backlog (${period})`,
          expected: `<= ${formatDefenseMoney(effTotBkVal, sheetCcy)}`,
          actual: funded.value,
          variance: funded.value - effTotBkVal,
          unit: "CURRENCY",
          status: "FAIL",
          detail: `Funded Backlog (${formatDefenseMoney(funded.value, sheetCcy)}) exceeds Total Backlog (${formatDefenseMoney(effTotBkVal, sheetCcy)}).`,
          refs: dedupRefs([funded.ref!, ...effTotBkRefs]),
        });
      }
      let fundedShareProofFailed = false;
      if (fundedShare.value !== undefined && funded.value !== undefined && effTotBkVal !== undefined && effTotBkVal > 0 && !fundedShare.err && !funded.err && !effTotBkBlocked) {
        const expShare = funded.value / effTotBkVal;
        const variance = fundedShare.value - expShare;
        const tol = pctTol(expShare);
        const passed = Math.abs(variance) <= tol;
        if (!passed) fundedShareProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_FUNDED_RATIO_PROOF",
          label: `Funded Backlog Share Proof (${period})`,
          expected: expShare,
          actual: fundedShare.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Funded (${formatDefenseMoney(funded.value, sheetCcy)}) / Total Backlog (${formatDefenseMoney(effTotBkVal, sheetCcy)}) = ${fmtPct(expShare)} vs reported ${fmtPct(fundedShare.value)}.`,
          refs: dedupRefs([funded.ref!, ...effTotBkRefs, fundedShare.ref!]),
        });
      }

      // 7. Government Contract Mix Sum = 100% (RT62-03: always FAIL if any subset > 100%; guard < 100% when Commercial/Other exists)
      const ffp = get("FFP_MIX");
      const cp = get("COST_PLUS_MIX");
      const tm = get("TM_MIX");
      const mixPresent = [ffp, cp, tm].filter((s) => s.value !== undefined && !s.err);
      const mixAnyErr = Boolean(ffp.err || cp.err || tm.err);
      if (mixPresent.length >= 2 && !mixAnyErr) {
        const sumMix = (ffp.value ?? 0) + (cp.value ?? 0) + (tm.value ?? 0);
        const variance = sumMix - 1.0;
        const tol = 0.005;
        const isCompleteSet =
          mixPresent.length === 3 ||
          (ffp.value !== undefined && cp.value !== undefined && tm.ref === undefined && !hasCommercialOtherMix);
        if (sumMix > 1.0 + tol || isCompleteSet) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: "DEF_CONTRACT_MIX_PROOF",
            label: `Government Contract Mix Sum Proof (${period})`,
            expected: 1.0,
            actual: sumMix,
            variance,
            unit: "PERCENT",
            status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
            detail: `FFP (${ffp.value !== undefined ? fmtPct(ffp.value) : "0.00%"}) + Cost-Plus (${cp.value !== undefined ? fmtPct(cp.value) : "0.00%"}) + T&M (${tm.value !== undefined ? fmtPct(tm.value) : "0.00%"}) = ${fmtPct(sumMix)} vs 100.00%.`,
            refs: dedupRefs([ffp.ref, cp.ref, tm.ref].filter((r): r is DefenseCellRef => Boolean(r))),
          });
        }
      }

      // 8. ASC 606-10-25-27 Cost-to-Cost % Complete Proof: Cum Costs / Total EAC Cost (RT62-05: halt dependent proofs on cumCosts > eacCost!)
      const cVal = get("CONTRACT_VALUE");
      const cumCosts = get("CUM_COSTS");
      const eacCost = get("TOTAL_EAC_COST");
      const pctComp = get("PCT_COMPLETE");
      const cumRev = get("CUM_REV_REC");
      const eacMargin = get("EAC_MARGIN");
      const fwdLoss = get("FWD_LOSS_RES");
      const cumCostsExceedsEac = Boolean(
        cumCosts.value !== undefined &&
          eacCost.value !== undefined &&
          eacCost.value > 0 &&
          !cumCosts.err &&
          !eacCost.err &&
          cumCosts.value > eacCost.value * 1.005,
      );
      if (cumCostsExceedsEac) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "CUM_COSTS_ERR",
          label: `Cumulative Costs Exceed Total EAC Cost (${period})`,
          expected: `<= ${formatDefenseMoney(eacCost.value!, sheetCcy)}`,
          actual: cumCosts.value!,
          variance: cumCosts.value! - eacCost.value!,
          unit: "CURRENCY",
          status: "FAIL",
          detail: `Cumulative Costs Incurred (${formatDefenseMoney(cumCosts.value!, sheetCcy)}) exceed Total Estimated Cost at Completion (${formatDefenseMoney(eacCost.value!, sheetCcy)}).`,
          refs: dedupRefs([cumCosts.ref!, eacCost.ref!]),
        });
      }
      let pctCompProofFailed = false;
      const computedPctComp =
        !cumCostsExceedsEac &&
        cumCosts.value !== undefined &&
        eacCost.value !== undefined &&
        eacCost.value > 0 &&
        !cumCosts.err &&
        !eacCost.err
          ? cumCosts.value / eacCost.value
          : undefined;
      if (pctComp.value !== undefined && computedPctComp !== undefined && !pctComp.err) {
        hasEacSignals = true;
        const variance = pctComp.value - computedPctComp;
        const tol = pctTol(computedPctComp);
        const passed = Math.abs(variance) <= tol;
        if (!passed) pctCompProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_EAC_PCT_COMPLETE_PROOF",
          label: `ASC 606 Cost-to-Cost % Complete Proof (${period})`,
          expected: computedPctComp,
          actual: pctComp.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Cum Costs (${formatDefenseMoney(cumCosts.value!, sheetCcy)}) / Total EAC Cost (${formatDefenseMoney(eacCost.value!, sheetCcy)}) = ${fmtPct(computedPctComp)} vs reported ${fmtPct(pctComp.value)}.`,
          refs: dedupRefs([cumCosts.ref!, eacCost.ref!, pctComp.ref!]),
        });
      }

      // 9. ASC 606 Cumulative Revenue Recognized Proof: Contract Value * % Complete (RT62-05: use computed % complete when reported % complete failed!)
      const effPctComp = pctCompProofFailed
        ? computedPctComp
        : pctComp.value !== undefined && !pctComp.err
          ? pctComp.value
          : computedPctComp;
      if (!cumCostsExceedsEac && cumRev.value !== undefined && cVal.value !== undefined && effPctComp !== undefined && !cumRev.err && !cVal.err && !pctComp.err) {
        hasEacSignals = true;
        const expCumRev = cVal.value * effPctComp;
        const variance = cumRev.value - expCumRev;
        const tol = moneyTol(expCumRev, cumRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_EAC_CUM_REV_PROOF",
          label: `ASC 606 Cumulative Revenue Proof (${period})`,
          expected: expCumRev,
          actual: cumRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Contract Value (${formatDefenseMoney(cVal.value, sheetCcy)}) × % Complete (${fmtPct(effPctComp)}) = ${formatDefenseMoney(expCumRev, sheetCcy)} vs Cumulative Revenue ${formatDefenseMoney(cumRev.value, sheetCcy)}.`,
          refs: dedupRefs([cVal.ref!, pctComp.ref, cumCosts.ref, eacCost.ref, cumRev.ref!].filter((r): r is DefenseCellRef => Boolean(r))),
        });
      }

      // 10. Program EAC Margin % Proof: (Contract Value - Total EAC Cost) / Contract Value
      let eacMarginProofFailed = false;
      if (eacMargin.value !== undefined && cVal.value !== undefined && cVal.value > 0 && eacCost.value !== undefined && !eacMargin.err && !cVal.err && !eacCost.err) {
        hasEacSignals = true;
        const expEacM = (cVal.value - eacCost.value) / cVal.value;
        const variance = eacMargin.value - expEacM;
        const tol = pctTol(expEacM);
        const passed = Math.abs(variance) <= tol;
        if (!passed) eacMarginProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_EAC_MARGIN_PROOF",
          label: `Program EAC Margin Proof (${period})`,
          expected: expEacM,
          actual: eacMargin.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `(Contract Value ${formatDefenseMoney(cVal.value, sheetCcy)} − Total EAC Cost ${formatDefenseMoney(eacCost.value, sheetCcy)}) / Contract Value = ${fmtPct(expEacM)} vs reported ${fmtPct(eacMargin.value)}.`,
          refs: dedupRefs([cVal.ref!, eacCost.ref!, eacMargin.ref!]),
        });
      }

      // 11. ASC 605-35 / ASC 606 Forward-Loss Reserve Proof (RT62-04: also FAIL non-zero reserve on profitable/breakeven contract + target-based tol + implied cumRev!)
      if (cVal.value !== undefined && eacCost.value !== undefined && fwdLoss.value !== undefined && !cVal.err && !eacCost.err && !fwdLoss.err) {
        hasEacSignals = true;
        if (eacCost.value <= cVal.value) {
          const tolZero = moneyTol(0, fwdLoss.localScale);
          if (Math.abs(fwdLoss.value) > tolZero) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: "DEF_FWD_LOSS_PROOF",
              label: `ASC 605-35 Forward-Loss Reserve Proof (${period})`,
              expected: 0,
              actual: fwdLoss.value,
              variance: fwdLoss.value,
              unit: "CURRENCY",
              status: "FAIL",
              detail: `Program is profitable/breakeven (Contract Value ${formatDefenseMoney(cVal.value, sheetCcy)} >= Total EAC Cost ${formatDefenseMoney(eacCost.value, sheetCcy)}), so ASC 605-35 / ASC 606 prohibits a Forward-Loss Reserve (${formatDefenseMoney(fwdLoss.value, sheetCcy)}).`,
              refs: dedupRefs([cVal.ref!, eacCost.ref!, fwdLoss.ref!]),
            });
          }
        } else {
          const totalContractLoss = eacCost.value - cVal.value;
          const effCumRevForLoss =
            cumRev.value !== undefined && !cumRev.err
              ? cumRev.value
              : cumCosts.value !== undefined && !cumCosts.err && eacCost.value > 0
                ? cVal.value * Math.min(1, cumCosts.value / eacCost.value)
                : undefined;
          const lossToDate =
            cumCosts.value !== undefined && effCumRevForLoss !== undefined && !cumCosts.err
              ? Math.max(0, cumCosts.value - effCumRevForLoss)
              : 0;
          const remainingForwardLoss = Math.max(0, totalContractLoss - lossToDate);
          const tolTotal = moneyTol(totalContractLoss, fwdLoss.localScale);
          const tolRem = moneyTol(remainingForwardLoss, fwdLoss.localScale);
          const matchesTotal = Math.abs(fwdLoss.value - totalContractLoss) <= tolTotal;
          const matchesRemaining = lossToDate > 0 && Math.abs(fwdLoss.value - remainingForwardLoss) <= tolRem;
          const passed = matchesTotal || matchesRemaining;
          const target = lossToDate > 0 && !matchesTotal ? remainingForwardLoss : totalContractLoss;
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: "DEF_FWD_LOSS_PROOF",
            label: `ASC 605-35 Forward-Loss Reserve Proof (${period})`,
            expected: target,
            actual: fwdLoss.value,
            variance: fwdLoss.value - target,
            unit: "CURRENCY",
            status: passed ? "PASS" : "FAIL",
            detail: `EAC Cost (${formatDefenseMoney(eacCost.value, sheetCcy)}) − Contract Value (${formatDefenseMoney(cVal.value, sheetCcy)}) = Total Loss ${formatDefenseMoney(totalContractLoss, sheetCcy)}${lossToDate > 0 ? ` (remaining unincurred ${formatDefenseMoney(remainingForwardLoss, sheetCcy)})` : ""} vs Forward-Loss Reserve ${formatDefenseMoney(fwdLoss.value, sheetCcy)}.`,
            refs: dedupRefs([cVal.ref!, eacCost.ref!, fwdLoss.ref!, ...(cumCosts.ref ? [cumCosts.ref] : []), ...(cumRev.ref ? [cumRev.ref] : [])]),
          });
        }
      }

      // 12. Defense / Segment Operating Margin Proof: Operating Income / Revenue
      const opInc = get("OP_INCOME");
      const opMargin = get("OP_MARGIN");
      let opMarginProofFailed = false;
      if (opMargin.value !== undefined && opInc.value !== undefined && rev.value !== undefined && rev.value > 0 && !opMargin.err && !opInc.err && !rev.err) {
        const expOm = opInc.value / rev.value;
        const variance = opMargin.value - expOm;
        const tol = pctTol(expOm);
        const passed = Math.abs(variance) <= tol;
        if (!passed) opMarginProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_SEG_OP_MARGIN_PROOF",
          label: `Defense Operating Margin Proof (${period})`,
          expected: expOm,
          actual: opMargin.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Operating Income (${formatDefenseMoney(opInc.value, sheetCcy)}) / Revenue (${formatDefenseMoney(rev.value, sheetCcy)}) = ${fmtPct(expOm)} vs reported ${fmtPct(opMargin.value)}.`,
          refs: dedupRefs([opInc.ref!, rev.ref!, opMargin.ref!]),
        });
      }

      // 13. Free Cash Flow Bridge Proof: OCF - |CapEx| = FCF
      const ocf = get("OCF");
      const capex = get("CAPEX");
      const fcf = get("FCF");
      const ni = get("NET_INCOME");
      const fcfConv = get("FCF_CONV");
      if (ocf.value !== undefined && capex.value !== undefined && fcf.value !== undefined && !ocf.err && !capex.err && !fcf.err) {
        const capexMag = Math.abs(capex.value);
        const expFcf = ocf.value - capexMag;
        const variance = fcf.value - expFcf;
        const tol = moneyTol(Math.max(Math.abs(ocf.value), Math.abs(expFcf)), fcf.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_FCF_BRIDGE_PROOF",
          label: `Free Cash Flow Bridge Proof (${period})`,
          expected: expFcf,
          actual: fcf.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Operating Cash Flow (${formatDefenseMoney(ocf.value, sheetCcy)}) − CapEx (${formatDefenseMoney(capexMag, sheetCcy)}) = ${formatDefenseMoney(expFcf, sheetCcy)} vs reported FCF ${formatDefenseMoney(fcf.value, sheetCcy)}.`,
          refs: dedupRefs([ocf.ref!, capex.ref!, fcf.ref!]),
        });
      }

      // 14. Free Cash Flow Conversion Proof: FCF / Net Income
      const effFcfVal =
        fcf.value !== undefined
          ? fcf.value
          : ocf.value !== undefined && capex.value !== undefined && !ocf.err && !capex.err
            ? ocf.value - Math.abs(capex.value)
            : undefined;
      let fcfConvProofFailed = false;
      if (fcfConv.value !== undefined && effFcfVal !== undefined && ni.value !== undefined && ni.value > 0 && !fcfConv.err && !fcf.err && !ni.err) {
        const expConv = effFcfVal / ni.value;
        const variance = fcfConv.value - expConv;
        const tol = pctTol(expConv);
        const passed = Math.abs(variance) <= tol;
        if (!passed) fcfConvProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_FCF_CONV_PROOF",
          label: `Free Cash Flow Conversion Proof (${period})`,
          expected: expConv,
          actual: fcfConv.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Free Cash Flow (${formatDefenseMoney(effFcfVal, sheetCcy)}) / Net Income (${formatDefenseMoney(ni.value, sheetCcy)}) = ${fmtPct(expConv)} vs reported ${fmtPct(fcfConv.value)}.`,
          refs: dedupRefs([fcf.ref, ocf.ref, capex.ref, ni.ref!, fcfConv.ref!].filter((r): r is DefenseCellRef => Boolean(r))),
        });
      }

      // Implied values for 5 Independent AMBER Watches (prefer computed when proof failed)
      const computedBtb =
        orders.value !== undefined && rev.value !== undefined && rev.value > 0 && !orders.err && !rev.err
          ? orders.value / rev.value
          : undefined;
      const impliedBtb = btbProofFailed ? computedBtb : btb.value !== undefined ? btb.value : computedBtb;

      const computedFundedShare =
        funded.value !== undefined && effTotBkVal !== undefined && effTotBkVal > 0 && !funded.err && !effTotBkBlocked
          ? funded.value / effTotBkVal
          : undefined;
      const impliedFundedShare = fundedShareProofFailed
        ? computedFundedShare
        : fundedShare.value !== undefined
          ? fundedShare.value
          : computedFundedShare;

      const computedEacMargin =
        cVal.value !== undefined && cVal.value > 0 && eacCost.value !== undefined && !cVal.err && !eacCost.err
          ? (cVal.value - eacCost.value) / cVal.value
          : undefined;
      const impliedEacMargin = eacMarginProofFailed
        ? computedEacMargin
        : eacMargin.value !== undefined
          ? eacMargin.value
          : computedEacMargin;

      const computedOpMargin =
        opInc.value !== undefined && rev.value !== undefined && rev.value > 0 && !opInc.err && !rev.err
          ? opInc.value / rev.value
          : undefined;
      const impliedOpMargin = opMarginProofFailed
        ? computedOpMargin
        : opMargin.value !== undefined
          ? opMargin.value
          : computedOpMargin;

      const computedFcfConv =
        effFcfVal !== undefined && ni.value !== undefined && ni.value > 0 && !fcf.err && !ni.err
          ? effFcfVal / ni.value
          : undefined;
      const impliedFcfConv = fcfConvProofFailed
        ? computedFcfConv
        : fcfConv.value !== undefined
          ? fcfConv.value
          : computedFcfConv;

      const computedBkCov =
        effTotBkVal !== undefined && rev.value !== undefined && rev.value > 0 && !effTotBkBlocked && !rev.err
          ? effTotBkVal / (rev.value * annFactor)
          : undefined;
      const impliedBkCov = bkCovProofFailed ? computedBkCov : bkCov.value !== undefined ? bkCov.value : computedBkCov;

      if (impliedBtb !== undefined && impliedBtb < 1.0) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_BTB_CONTRACTION_WATCH",
          label: `Defense Book-to-Bill Contraction Watch (${period})`,
          expected: ">= 1.00x",
          actual: impliedBtb,
          variance: impliedBtb - 1.0,
          unit: "RATIO_X",
          status: "WARNING",
          detail: `Book-to-Bill ratio fell to ${impliedBtb.toFixed(2)}x (< 1.00x replacement threshold) — contract backlog runoff risk.`,
          refs: dedupRefs([orders.ref, rev.ref, btb.ref].filter((r): r is DefenseCellRef => Boolean(r))),
        });
      }
      if (impliedFundedShare !== undefined && impliedFundedShare < 0.5) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_UNFUNDED_HEAVY_WATCH",
          label: `Unfunded Backlog Appropriation Risk Watch (${period})`,
          expected: ">= 50.00% Funded",
          actual: impliedFundedShare,
          variance: impliedFundedShare - 0.5,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Funded Backlog is only ${fmtPct(impliedFundedShare)} of Total Backlog (< 50% threshold) — high exposure to Congressional Continuing Resolutions & option non-exercise.`,
          refs: dedupRefs([funded.ref, ...effTotBkRefs, fundedShare.ref].filter((r): r is DefenseCellRef => Boolean(r))),
        });
      }
      if (ffp.value !== undefined && !ffp.err && ffp.value > 0.6) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_FFP_RISK_WATCH",
          label: `High Fixed-Price (FFP) Cost-Overrun Exposure Watch (${period})`,
          expected: "<= 60.00% FFP Mix",
          actual: ffp.value,
          variance: ffp.value - 0.6,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Firm-Fixed-Price (FFP) contracts represent ${fmtPct(ffp.value)} of revenue (> 60% threshold) — contractor bears 100% of inflation & schedule overrun risk.`,
          refs: dedupRefs([ffp.ref!]),
        });
      }
      if (impliedEacMargin !== undefined && impliedEacMargin < 0) {
        hasEacSignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_EAC_LOSS_WATCH",
          label: `ASC 605-35 Forward-Loss Program EAC Watch (${period})`,
          expected: ">= 0.00% EAC Margin",
          actual: impliedEacMargin,
          variance: impliedEacMargin,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Program EAC margin is negative (${fmtPct(impliedEacMargin)}) — mandatory immediate recognition of full estimated contract loss under ASC 605-35 / ASC 606.`,
          refs: dedupRefs([cVal.ref, eacCost.ref, eacMargin.ref, fwdLoss.ref].filter((r): r is DefenseCellRef => Boolean(r))),
        });
      }
      if (impliedFcfConv !== undefined && impliedFcfConv < 0.8 && (ni.value === undefined || ni.value > 0)) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "DEF_LOW_FCF_CONV_WATCH",
          label: `Low FCF Conversion / Unbilled Receivable Watch (${period})`,
          expected: ">= 80.00% of Net Income",
          actual: impliedFcfConv,
          variance: impliedFcfConv - 0.8,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Free Cash Flow conversion is ${fmtPct(impliedFcfConv)} (< 80% prime defense benchmark) — inspect unbilled contract assets (ASC 606) & progress-payment milestone delays.`,
          refs: dedupRefs([fcf.ref, ocf.ref, capex.ref, ni.ref, fcfConv.ref].filter((r): r is DefenseCellRef => Boolean(r))),
        });
      }

      const periodMoneyTol = moneyTol(
        Math.max(effTotBkVal ?? 0, rev.value ?? 0, cVal.value ?? 0, 1),
        sheetMoneyScale,
      );

      schedule.push({
        sheet: sheet.name,
        period,
        periodColIdx: pc.colIdx,
        currency: sheetCcy,
        granularity: pMeta.granularity,
        annualizationFactor: annFactor,
        moneyTol: periodMoneyTol,
        begBacklog: begBk.value,
        newOrders: orders.value,
        backlogAdj: bkAdj.value,
        fundedBacklog: funded.value,
        unfundedBacklog: unfunded.value,
        totalBacklog: effTotBkVal,
        revenue: rev.value,
        bookToBill: impliedBtb,
        backlogCoverageYrs: impliedBkCov,
        fundedSharePct: impliedFundedShare,
        ffpMixPct: ffp.value,
        costPlusMixPct: cp.value,
        tmMixPct: tm.value,
        contractValue: cVal.value,
        cumCostsIncurred: cumCosts.value,
        totalEacCost: eacCost.value,
        pctComplete: effPctComp,
        cumRevRecognized: cumRev.value,
        eacMarginPct: impliedEacMargin,
        fwdLossReserve: fwdLoss.value !== undefined ? Math.abs(fwdLoss.value) : undefined,
        opIncome: opInc.value,
        opMarginPct: impliedOpMargin,
        ocf: ocf.value,
        capex: capex.value !== undefined ? Math.abs(capex.value) : undefined,
        fcf: effFcfVal,
        netIncome: ni.value,
        fcfConversionPct: impliedFcfConv,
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
  const latestWithCcy = <T>(getter: (s: DefensePeriodSchedule) => T | undefined): { value?: T; currency?: string } => {
    for (let i = orderedSched.length - 1; i >= 0; i--) {
      const s = orderedSched[i]!;
      const v = getter(s);
      if (v !== undefined) return { value: v, currency: s.currency };
    }
    return {};
  };

  const latestBk = latestWithCcy((s) => s.totalBacklog);
  const standardLabel = hasEacSignals
    ? "FAR / CAS / ASC 606-10-25-27 Defense, Aerospace & Program EAC Accounting"
    : "FAR / CAS / ASC 606 Defense, Aerospace & Gov Contracting Economics";

  const metrics: DefenseAuditMetrics = {
    standardLabel,
    periodCount: schedule.length,
    latestPeriod: orderedSched[orderedSched.length - 1]?.period,
    latestTotalBacklog: latestBk.value,
    latestTotalBacklogCurrency: latestBk.currency,
    latestFundedSharePct: latestWithCcy((s) => s.fundedSharePct).value,
    latestBookToBill: latestWithCcy((s) => s.bookToBill).value,
    latestBacklogCoverageYrs: latestWithCcy((s) => s.backlogCoverageYrs).value,
    latestFfpMixPct: latestWithCcy((s) => s.ffpMixPct).value,
    latestEacMarginPct: latestWithCcy((s) => s.eacMarginPct).value,
    latestOpMarginPct: latestWithCcy((s) => s.opMarginPct).value,
    latestFcfConversionPct: latestWithCcy((s) => s.fcfConversionPct).value,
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

export function buildDefenseAeroAuditMemoMarkdown(
  report: DefenseAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Defense, Aerospace & Government Contracting Audit Memo");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / Prime Contractor:** ${mdCell(engagement.clientName)}`);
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
  if (report.metrics.latestTotalBacklog !== undefined) {
    lines.push(
      `- **Total Contract Backlog:** ${formatDefenseMoney(report.metrics.latestTotalBacklog, report.metrics.latestTotalBacklogCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestFundedSharePct !== undefined) {
    lines.push(`- **Funded Backlog Share:** ${fmtPct(report.metrics.latestFundedSharePct)}`);
  }
  if (report.metrics.latestBookToBill !== undefined) {
    lines.push(`- **Book-to-Bill Ratio:** ${report.metrics.latestBookToBill.toFixed(2)}x`);
  }
  if (report.metrics.latestBacklogCoverageYrs !== undefined) {
    lines.push(`- **Backlog Coverage:** ${report.metrics.latestBacklogCoverageYrs.toFixed(2)} years`);
  }
  if (report.metrics.latestFfpMixPct !== undefined) {
    lines.push(`- **Fixed-Price (FFP) Contract Mix:** ${fmtPct(report.metrics.latestFfpMixPct)}`);
  }
  if (report.metrics.latestEacMarginPct !== undefined) {
    lines.push(`- **Program EAC Margin:** ${fmtPct(report.metrics.latestEacMarginPct)}`);
  }
  if (report.metrics.latestOpMarginPct !== undefined) {
    lines.push(`- **Defense Operating Margin:** ${fmtPct(report.metrics.latestOpMarginPct)}`);
  }
  if (report.metrics.latestFcfConversionPct !== undefined) {
    lines.push(`- **FCF Conversion:** ${fmtPct(report.metrics.latestFcfConversionPct)}`);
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
  const fmtVal = (v: number | string, u: DefenseAuditCheck["unit"], ccy: string): string => {
    if (typeof v === "string") return mdCell(v);
    if (u === "CURRENCY") return formatDefenseMoney(v, ccy);
    if (u === "PERCENT") return fmtPct(v);
    if (u === "RATIO_X") return `${v.toFixed(2)}x`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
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
