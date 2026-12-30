/**
 * Crossfoot v6.1.0 — Institutional ASC 946 / IFRS 10 Private Equity, Venture Capital & Hedge Fund
 * NAV Waterfall, Partner Capital Account (PCAP) Rollforward, Unfunded Commitment Rollforward,
 * Carried Interest / 8% Preferred Return Hurdle, Management Fee & ILPA Multiples (TVPI / DPI / RVPI) Audit Engine!
 *
 * Deterministic zero-upload verification for PE/VC CFOs, Fund Administrators (Carta, SS&C, Citco, Alter Domus, Apex),
 * Big 4 Alternative Investment auditors & Institutional LPs:
 *  1. Partner Capital Account / Fund NAV Rollforward (`ASC 946-205` / `ILPA`):
 *     - Beg NAV + Capital Calls / Contributions − Distributions + Net Investment Income / (Loss)
 *       + Net Realized Gain / (Loss) + Change in Unrealized Appreciation / (Depreciation)
 *       − Management Fees − Carried Interest / Incentive Allocation + FX / Other === End NAV
 *     - Chronological Consecutive-Period Opening Carryforward proof
 *  2. LP / GP Ending NAV Split Tie-Out:
 *     - LP Ending NAV + GP Ending NAV === Total Fund Ending NAV
 *  3. Unfunded / Remaining Commitment Rollforward (`ILPA`):
 *     - Total Committed Capital − Cumulative Paid-In Capital (Called) + Recallable Distributions === Unfunded Commitment
 *     - Beg Unfunded Commitment − Period Capital Calls + Recallable Distributions === End Unfunded Commitment
 *  4. ILPA / CFA Institute Fund Performance Multiples Proof (`DPI`, `RVPI`, `TVPI`):
 *     - DPI === Cumulative Distributions / Paid-In Capital (PIC)
 *     - RVPI === Ending NAV (Residual Value) / Paid-In Capital (PIC)
 *     - TVPI === DPI + RVPI (and (Cumulative Distributions + Ending NAV) / Paid-In Capital)
 *  5. American / European Distribution Waterfall & Management Fee Proofs:
 *     - Total Distributions === Return of Capital (ROC) + Preferred Return (Hurdle) + GP Catch-Up + Carried Interest + LP Residual Profit Split
 *     - Management Fee Rate Proof: Management Fees === Fee Basis (Committed / Invested Capital) × Management Fee Rate
 *  6. Institutional LP / GP Risk Watches (AMBER — all independent!):
 *     - High Unrealized Paper-Gain Concentration Watch: `RVPI / TVPI > 75%` when `TVPI >= 1.5x`
 *     - Elevated Management Fee Drag Watch: `Annual Management Fees / Committed Capital > 2.5%`
 *     - Underwater Fund / J-Curve Watch: `TVPI < 1.0x`
 *     - GP Carried Interest Clawback Exposure Watch: GP Carry Distributed / Accrued > 0 while cumulative fund profit < 0 (or `TVPI < 1.0x`)
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export interface FundNavCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type FundNavCheckKind =
  | "FUND_NAV_ROLLFORWARD_PROOF"
  | "FUND_LP_GP_SPLIT_PROOF"
  | "FUND_COMMITMENT_PROOF"
  | "FUND_MULTIPLES_PROOF"
  | "FUND_WATERFALL_FEE_PROOF"
  | "FUND_LP_RISK_WATCH"
  | "FUND_EVAL_ERROR";

export interface FundNavAuditCheck {
  id: string;
  kind: FundNavCheckKind;
  accountKey?: string;
  sheet: string;
  period?: string;
  priorPeriod?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: FundNavCellRef[];
}

export interface FundNavPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // Partner Capital Account (PCAP) / NAV Rollforward
  begNav?: number;
  capitalCalls?: number;
  distributions?: number;
  netInvestmentIncome?: number;
  netRealizedGainLoss?: number;
  netUnrealizedGainLoss?: number;
  managementFees?: number;
  carriedInterest?: number;
  navFxOther?: number;
  endNav?: number;
  lpEndNav?: number;
  gpEndNav?: number;
  // Commitments & Paid-In Capital
  totalCommitments?: number;
  cumulativePaidIn?: number;
  cumulativeDistributions?: number;
  recallableDistributions?: number;
  begUnfundedCommitment?: number;
  endUnfundedCommitment?: number;
  // ILPA Multiples
  reportedDpi?: number;
  reportedRvpi?: number;
  reportedTvpi?: number;
  reportedNetIrr?: number;
  reportedGrossIrr?: number;
  // Distribution Waterfall & Fee Basis
  waterfallRoc?: number;
  waterfallPrefReturn?: number;
  waterfallGpCatchup?: number;
  waterfallCarrySplit?: number;
  waterfallLpResidual?: number;
  waterfallTotalDist?: number;
  managementFeeRate?: number;
  feeBasisCapital?: number;
  refs: FundNavCellRef[];
}

export interface FundNavMetrics {
  standardLabel: string;
  periodCount: number;
  hasNavRollforward: boolean;
  hasCommitmentSchedule: boolean;
  hasMultiples: boolean;
  hasWaterfall: boolean;
  latestEndNav?: number;
  latestNavCurrency?: string;
  latestNavSheet?: string;
  latestTvpi?: number;
  latestDpi?: number;
  latestRvpi?: number;
  latestMultiplesSheet?: string;
  latestUnfundedCommitment?: number;
  latestUnfundedCurrency?: string;
}

export interface FundNavAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: FundNavMetrics;
  schedule: FundNavPeriodSchedule[];
  checks: FundNavAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface FundNavAuditOptions {
  materiality?: number;
  currency?: string;
}

type FundKey =
  | "BEG_NAV"
  | "CAP_CALLS"
  | "DISTRIBUTIONS"
  | "NII"
  | "REALIZED_GL"
  | "UNREALIZED_GL"
  | "MGMT_FEES"
  | "CARRIED_INT"
  | "NAV_FX_OTHER"
  | "END_NAV"
  | "LP_END_NAV"
  | "GP_END_NAV"
  | "TOTAL_COMMITMENTS"
  | "CUM_PAID_IN"
  | "CUM_DIST"
  | "RECALLABLE_DIST"
  | "BEG_UNFUNDED"
  | "END_UNFUNDED"
  | "DPI"
  | "RVPI"
  | "TVPI"
  | "NET_IRR"
  | "GROSS_IRR"
  | "WF_ROC"
  | "WF_PREF"
  | "WF_CATCHUP"
  | "WF_CARRY"
  | "WF_LP_RESIDUAL"
  | "WF_TOTAL_DIST"
  | "MGMT_FEE_RATE"
  | "FEE_BASIS";

const MULTIPLE_KEYS = new Set<FundKey>(["DPI", "RVPI", "TVPI"]);
const RATE_KEYS = new Set<FundKey>(["NET_IRR", "GROSS_IRR", "MGMT_FEE_RATE"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|euros?|€)\b|€/i.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/i.test(text)) return "GBP";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\b(?:JPY|¥)\b|¥/i.test(text)) return "JPY";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bHKD\b|(?<![A-Z&])HK\$/i.test(text)) return "HKD";
  if (/\bNZD\b|(?<![A-Z&])NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|(?<![A-Z&])MX\$/i.test(text)) return "MXN";
  if (/\bCAD\b|(?<![A-Z&])CA?\$|(?<![A-Z&])C\$/i.test(text)) return "CAD";
  if (/\bUSD\b|(?<![A-Z&])US\$/i.test(text)) return "USD";
  if (/\bSGD\b|(?<![A-Z&])S\$/i.test(text)) return "SGD";
  if (/\bBRL\b|(?<![A-Z&])R\$/i.test(text)) return "BRL";
  if (/\bAUD\b|(?<![A-Z&])A\$/i.test(text)) return "AUD";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bDKK\b/i.test(text)) return "DKK";
  if (/(?<![A-Z])\$/.test(text)) return "USD";
  return null;
}

function currencySymbol(code: string): string {
  switch (code.toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY":
    case "CNY": return "¥";
    case "KRW": return "₩";
    case "CHF": return "CHF ";
    case "HKD": return "HK$";
    case "SGD": return "S$";
    case "NZD": return "NZ$";
    case "MXN": return "MX$";
    case "BRL": return "R$";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "INR": return "₹";
    default: return `${code.toUpperCase()} `;
  }
}

function fmtCurrency(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(v);
  if (abs < 0.005) return `${sym}0.00`;
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtMult(v: number): string {
  return `${v.toFixed(2)}x`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function inferScaleFromText(text: string): number {
  // RT51-09: Reject share-class / series / exhibit single-letter parens like "Class (B)" or "LP (M)"!
  const cleaned = text.replace(/\b(?:class|series|tranche|share|tier|annex|exhibit|schedule|lp|gp|fund)\s*\(\s*[a-zA-Z]\s*\)/gi, " ");
  if (
    /\b(?:in\s+)?(?:(?:[A-Z]{2,3}|euros?)\s+)?billions?\b|\(\s*(?:in\s+)?(?:(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|CNY|HKD|SGD)\s+|[\$€£¥₹])\s*(?:bn|[bB])\s*\)|\(\s*in\s+(?:bn|[bB])\s*\)|(?:[\$€£¥₹]|\b(?:EUR|USD|GBP|CHF|CAD|AUD)\s+)bn\b/i.test(
      cleaned,
    )
  ) {
    return 1e9;
  }
  if (
    /\b(?:in\s+)?(?:(?:[A-Z]{2,3}|euros?)\s+)?millions?\b|\(\s*(?:in\s+)?(?:(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|CNY|HKD|SGD)\s+|[\$€£¥₹])\s*(?:mn|mm|[mM])\s*\)|\(\s*in\s+(?:mn|mm|[mM])\s*\)|\(\s*(?:mn|mm)\s*\)|(?:[\$€£¥₹]|\b(?:EUR|USD|GBP|CHF|CAD|AUD)\s+)(?:mn|mm)\b/i.test(
      cleaned,
    )
  ) {
    return 1e6;
  }
  if (
    /\b(?:in\s+)?(?:(?:[A-Z]{2,3}|euros?)\s+)?thousands?\b|\(\s*(?:in\s+)?(?:(?:USD|EUR|GBP|CHF|CAD|AUD|JPY|CNY|HKD|SGD)\s+|[\$€£¥₹])?\s*000s?\s*\)|\(\s*(?:in\s+)?(?:(?:USD|EUR|GBP|CHF|CAD|AUD)\s+|[\$€£¥₹])\s*[kK]\s*\)/i.test(
      cleaned,
    )
  ) {
    return 1e3;
  }
  return 1;
}

function colIdxToLetters(col0: number): string {
  let n = col0 + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function cellNumericValue(cell: XlsxCellModel | undefined): number | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || s === "-" || s === "—" || s === "–" || /^n\/a$/i.test(s) || EXCEL_ERROR_RE.test(s)) return null;
    const isParen = /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|NZD|MXN|BRL|INR|KRW|US|CA|HK|NZ|MX)?\s*[$€£¥₹₩]?\s*)?\([^)]*\)\s*[%xX]?$/i.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s) || /\(\s*[\d.,]+\s*\)\s*%$/.test(s);
    const cleaned = s
      .replace(/[(),$€£¥₹₩%xX\s,]/g, "")
      .replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|NZD|MXN|BRL|INR|KRW|US|CA|HK|NZ|MX)/i, "");
    if (!cleaned || !/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(cleaned)) return null;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    const signed = isParen ? -Math.abs(n) : n;
    return isPct ? signed / 100 : signed;
  }
  return null;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  if (typeof cell.evaluatedValue === "string" && EXCEL_ERROR_RE.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && EXCEL_ERROR_RE.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.rawType === "error") {
    const raw = typeof cell.cachedValue === "string" ? cell.cachedValue.trim().toUpperCase() : "";
    return raw || "#ERROR!";
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function normalizeLabel(s: string): string {
  return s.replace(/[\u2010-\u2015\u2212]/g, "-").replace(/\s+/g, " ").trim();
}

function stripOnlyUnitParens(s: string): string {
  return s
    .replace(/\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|jpy|cny|rmb|krw|hkd|sgd|nzd|mxn|brl|inr|us\$|ca\$|\$[kmb]|000s?)\s*\)/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isFundNavContext(text: string): boolean {
  return /\b(?:asc\s*946|ilpa\b|partner(?:s'?|')?\s+capital|pcap\b|fund\s+nav|net\s+asset\s+value|private\s+equity|venture\s+capital|carried\s+interest|preferred\s+return|distribution\s+waterfall|unfunded\s+commitments?|\btvpi\b|\bdpi\b|\brvpi\b|paid[\s-]+in\s+capital)\b/i.test(
    text,
  );
}

function isIfrsFundContext(text: string): boolean {
  return /\b(?:ifrs\s*10|ifrs\b|investment\s+entit(?:y|ies)|aifmd|luxembourg|icav)\b/i.test(text);
}

function isUsGaapFundContext(text: string): boolean {
  return /\b(?:asc\s*946|us\s*gaap|u\.s\.\s*gaap|ilpa\b)\b/i.test(text);
}

interface ParsedFundPeriod {
  granularity: string;
  seq: number;
  endSortKey: number;
  periodsPerYear: number;
  calendarMonthIndex?: number; // year * 12 + (month - 1) for exact calendar date spacing
}

function parseFundPeriodOrder(label: string): ParsedFundPeriod | null {
  const stripped = label.trim().replace(/\s*\(\s*(?:est\.?|e|p|a|act\.?|actual|proj\.?|projected|budget|audited|unaudited|prelim\.?|preliminary)\s*\)\s*$/i, "").trim();
  const pure = parsePureTemporalPeriod(stripped);
  if (pure) {
    if (pure.granularity === "YEAR") {
      return { granularity: "YEAR", seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, periodsPerYear: 1 };
    }
    if (pure.granularity === "HALF") {
      const yr = Math.floor(pure.seq / 2);
      const half = (pure.seq % 2) + 1;
      return { granularity: "HALF", seq: pure.seq, endSortKey: yr * 10000 + (half === 1 ? 630 : 1231), periodsPerYear: 2 };
    }
    if (pure.granularity === "QUARTER") {
      const yr = Math.floor(pure.seq / 4);
      const q = (pure.seq % 4) + 1;
      const md = q === 1 ? 331 : q === 2 ? 630 : q === 3 ? 930 : 1231;
      return { granularity: "QUARTER", seq: pure.seq, endSortKey: yr * 10000 + md, periodsPerYear: 4 };
    }
    return { granularity: pure.granularity, seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, periodsPerYear: 1 };
  }
  const trimmed = stripped;
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  // RT51-08: Support monthly Hedge Fund NAV columns ("Jan 2025", "January 2025", "2025-01")!
  const isoMon = /^((?:19|20)\d{2})-(\d{2})$/.exec(trimmed);
  if (isoMon) {
    const yr = Number(isoMon[1]);
    const mo = Number(isoMon[2]);
    if (mo >= 1 && mo <= 12) {
      return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, periodsPerYear: 12, calendarMonthIndex: yr * 12 + (mo - 1) };
    }
  }
  const monYr = /^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+((?:19|20)\d{2})$/i.exec(trimmed);
  if (monYr) {
    const mo = monMap[monYr[1]!.slice(0, 3).toLowerCase()] ?? 1;
    const yr = Number(monYr[2]);
    return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + 28, periodsPerYear: 12, calendarMonthIndex: yr * 12 + (mo - 1) };
  }
  const makeDatePeriod = (yr: number, mo: number, day: number): ParsedFundPeriod => ({
    granularity: "CAL_DATE",
    seq: yr * 12 + (mo - 1),
    endSortKey: yr * 10000 + mo * 100 + day,
    periodsPerYear: 1,
    calendarMonthIndex: yr * 12 + (mo - 1),
  });
  const iso = /^((?:19|20)\d{2})-(\d{2})-(\d{2})$/.exec(trimmed);
  if (iso) return makeDatePeriod(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  const euDot = /^(\d{1,2})\.(\d{1,2})\.((?:19|20)\d{2})$/.exec(trimmed);
  if (euDot) return makeDatePeriod(Number(euDot[3]), Number(euDot[2]), Number(euDot[1]));
  const euDayMon = /^(?:(?:as\s+of|as\s+at|year\s+ended|quarter\s+ended|for\s+the\s+(?:year|period)\s+ended)\s+)?(\d{1,2})\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?),?\s+((?:19|20)\d{2})$/i.exec(
    trimmed,
  );
  if (euDayMon) {
    const mo = monMap[euDayMon[2]!.slice(0, 3).toLowerCase()] ?? 12;
    return makeDatePeriod(Number(euDayMon[3]), mo, Number(euDayMon[1]));
  }
  const m = /^(?:(?:as\s+of|as\s+at|year\s+ended|quarter\s+ended|fiscal\s+year\s+ended|for\s+the\s+(?:year|period)\s+ended)\s+)?(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    trimmed,
  );
  if (m) {
    const mo = monMap[m[1]!.slice(0, 3).toLowerCase()] ?? 12;
    return makeDatePeriod(Number(m[3]), mo, Number(m[2]));
  }
  return null;
}

type ActiveFundSection = "PCAP" | "COMMITMENT" | "WATERFALL" | "MULTIPLES" | undefined;

const FUND_BEG_RE = /\b(?:beginning|opening|start\s+of\s+(?:the\s+)?(?:period|year|quarter)|jan(?:uary)?\s*1\b)/i;
const FUND_END_RE = /\b(?:ending|closing|end\s+of\s+(?:the\s+)?(?:period|year|quarter)|year[\s-]*end|dec(?:ember)?\s*31\b)/i;

function classifyFundNavRow(rawLabel: string, activeSection?: ActiveFundSection): FundKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|total\s+assets|total\s+liabilities|revenue|total\s+revenue|ebitda|operating\s+income)\b/i.test(l)) {
    return null;
  }
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();

  // 1. Multiples & Rates (check BEFORE metric blocklist! RT51-06: support parenthetical ILPA names & Gross TVPI/MOIC!)
  if (/^(?:(?:net|gross)\s+)?(?:dpi(?:\s+distributions?\s+to\s+paid[\s-]+in(?:\s+capital)?)?|distributions?\s+to\s+paid[\s-]+in(?:\s+capital)?)(?:\s*x)?$/i.test(lNoParen)) {
    return "DPI";
  }
  if (/^(?:(?:net|gross)\s+)?(?:rvpi(?:\s+residual\s+value\s+to\s+paid[\s-]+in(?:\s+capital)?)?|residual\s+value\s+to\s+paid[\s-]+in(?:\s+capital)?)(?:\s*x)?$/i.test(lNoParen)) {
    return "RVPI";
  }
  if (/^(?:(?:net|gross)\s+)?(?:tvpi(?:\s+total\s+value\s+to\s+paid[\s-]+in(?:\s+capital)?)?|total\s+value\s+to\s+paid[\s-]+in(?:\s+capital)?|moic)(?:\s*x)?$/i.test(lNoParen)) {
    return "TVPI";
  }
  if (/^(?:net\s+irr|lp\s+net\s+irr)(?:\s*%)?$/i.test(lNoParen)) return "NET_IRR";
  if (/^(?:gross\s+irr|fund\s+gross\s+irr)(?:\s*%)?$/i.test(lNoParen)) return "GROSS_IRR";
  if (/^(?:annual\s+)?management\s+fee\s+rate(?:\s*%)?$/i.test(lNoParen)) return "MGMT_FEE_RATE";

  // Reject standalone rate / percentage metric rows (e.g. "Preferred Return Rate", "Carry %")
  if (/(?:\brate\b|\bpct\b|\bpercent\b|\bmultiple\b|\bratio\b|\bmargin\b|\byield\b|\bbps\b|\bcount\b|\bshares?\b|\bin\s+days\b|\birr\b|\bmoic\b|%\s*$)/i.test(lNoParen)) {
    // Allow inline tier descriptors like "Carried Interest (20%)" where lNoParen ends in `20%` ONLY if preceded by waterfall/fee noun!
    const isDescriptiveTierPct = /\b(?:preferred\s+return|hurdle|catch[\s-]*up|carried\s+interest|gp\s+carry|lp\s+(?:residual|profit|split)|management\s+fees?)\b/i.test(lNoParen) && !/\brate\b|\bpercent\b|\bpct\b/i.test(lNoParen);
    if (!isDescriptiveTierPct) return null;
  }

  // RT51-04: Strip inline percentage tier descriptors ("8% Preferred Return", "20% Carried Interest", "Carried Interest (20%)", "2% Management Fee")
  const lTier = lNoParen.replace(/\b\d+(?:\.\d+)?%\s*/g, " ").replace(/\s+/g, " ").trim();

  // 2. Distribution Waterfall Tiers (checked ABOVE generic PCAP rows & NOT blocked by inline `%`!)
  if (/\b(?:return\s+of\s+capital|tier\s*1\b.*\broc\b|\broc\b\s+tier)\b/i.test(lTier)) return "WF_ROC";
  if (/\b(?:preferred\s+return|hurdle\s+return|pref\s+return(?:\s+tier)?)\b/i.test(lTier)) return "WF_PREF";
  if (/\b(?:gp\s+catch[\s-]*up|general\s+partner\s+catch[\s-]*up|catch[\s-]*up(?:\s+tier)?)\b/i.test(lTier)) return "WF_CATCHUP";
  if (/\b(?:lp\s+residual(?:\s+profit)?(?:\s+split)?|lp\s+split|lp\s+profit\s+split)\b/i.test(lTier)) return "WF_LP_RESIDUAL";
  if (/\b(?:total\s+waterfall\s+distributions?|waterfall\s+total\s+distributions?)\b/i.test(lTier)) return "WF_TOTAL_DIST";
  if (activeSection === "WATERFALL" && /\b(?:carried\s+interest|gp\s+carry|gp\s+profit\s+split)\b/i.test(lTier)) {
    return "WF_CARRY";
  }
  if (/\b(?:waterfall\s+carried\s+interest|gp\s+carry\s+split)\b/i.test(lTier) || /\b20%\s*(?:carried\s+interest|gp\s+carry)\b/i.test(lNoParen)) {
    return "WF_CARRY";
  }

  // Remaining generic `%` guard for non-waterfall lines (excluding "2% Management Fee")
  if (/%/.test(lNoParen) && !/\bmanagement\s+fees?\b/i.test(lTier)) return null;

  // 3. Unfunded & Total Capital Commitments (ILPA — RT51-06: support singular "Total Commitment" / "LP Commitment" & "Distributions (Recallable)"!)
  if (
    /\b(?:(?:total|lp|fund|limited\s+partner)\s+)?(?:committed\s+capital|(?:capital\s+)?commitments?)\b/i.test(lTier) &&
    !/\b(?:unfunded|remaining|undrawn)\b/i.test(lTier)
  ) {
    return "TOTAL_COMMITMENTS";
  }
  if (/\b(?:fee\s+basis(?:\s+capital)?|management\s+fee\s+basis)\b/i.test(lTier)) return "FEE_BASIS";
  if (/\b(?:cumulative\s+)?(?:paid[\s-]+in\s+capital|capital\s+called\s+to\s+date|cumulative\s+(?:capital\s+)?(?:calls?|contributions?))\b/i.test(lTier)) {
    return "CUM_PAID_IN";
  }
  if (/\b(?:cumulative\s+distributions?(?:\s+to\s+date)?|total\s+cumulative\s+distributions?|distributions?\s+since\s+inception)\b/i.test(lTier)) {
    return "CUM_DIST";
  }
  if (/\b(?:recallable\s+distributions?|distributions?\s+recallable)\b/i.test(lTier)) return "RECALLABLE_DIST";
  if (/\b(?:unfunded|remaining|undrawn)\s+(?:capital\s+)?commitments?\b/i.test(lTier)) {
    if (FUND_BEG_RE.test(lTier)) return "BEG_UNFUNDED";
    if (FUND_END_RE.test(lTier)) return "END_UNFUNDED";
    return "END_UNFUNDED";
  }

  // 4. LP / GP Split Ending NAV (RT51-05: NEVER capture Beginning LP/GP Capital Account rows! RT51-06: support "LP Ending Capital" / "GP Ending Capital"!)
  if (
    !FUND_BEG_RE.test(lTier) &&
    /\b(?:lp|limited\s+partner(?:s'?|')?)\s+(?:ending\s+)?(?:nav|net\s+asset\s+value|capital(?:\s+account)?)\b/i.test(lTier)
  ) {
    return "LP_END_NAV";
  }
  if (
    !FUND_BEG_RE.test(lTier) &&
    /\b(?:gp|general\s+partner(?:s'?|')?)\s+(?:ending\s+)?(?:nav|net\s+asset\s+value|capital(?:\s+account)?)\b/i.test(lTier)
  ) {
    return "GP_END_NAV";
  }

  // 5. Partner Capital Account (PCAP) / Fund NAV Rollforward (ASC 946-205 — RT51-06: support "Net Assets", "Partners' Capital", standalone "NAV"!)
  const mentionsNavOrCap = /\b(?:nav\b|net\s+asset\s+value|net\s+assets|partner(?:s'?|')?\s+capital|capital\s+account|fund\s+capital)\b/i.test(lTier);
  if (mentionsNavOrCap || activeSection === "PCAP") {
    if (FUND_BEG_RE.test(lTier) && (mentionsNavOrCap || /\bbalance\b/i.test(lTier))) return "BEG_NAV";
    if (FUND_END_RE.test(lTier) && (mentionsNavOrCap || /\bbalance\b/i.test(lTier))) return "END_NAV";
  }
  if (/^(?:total\s+|fund\s+)?(?:net\s+asset\s+value|nav)$/i.test(lTier)) return "END_NAV";

  if (/\b(?:(?:period\s+)?(?:capital\s+calls?|capital\s+called|capital\s+contributions?|partner\s+contributions?|contributions?\s+from\s+partners?|drawdowns?))\b/i.test(lTier) || /^contributions?$/i.test(lTier)) {
    return "CAP_CALLS";
  }
  if (/\b(?:net\s+investment\s+income(?:\s*\/?\s*loss)?|net\s+investment\s+loss|\bnii\b)\b/i.test(lTier)) return "NII";
  if (/\b(?:net\s+)?realized\s+(?:gains?|losses?|gain\s*\/?\s*loss(?:es)?)\b/i.test(lTier)) return "REALIZED_GL";
  if (
    /\b(?:(?:net\s+)?(?:change\s+in\s+)?unrealized\s+(?:appreciation|depreciation|gains?|losses?|gain\s*\/?\s*loss(?:es)?)|net\s+appreciation(?:\s*\/?\s*depreciation)?)\b/i.test(
      lTier,
    )
  ) {
    return "UNREALIZED_GL";
  }
  // RT51-06: Exclude "Management Fee Offset / Waiver / Rebate" from MGMT_FEES so it never collides or double-subtracts!
  if (/\b(?:management\s+fees?|advisory\s+fees?)\b/i.test(lTier) && !/\b(?:offset|waiver|rebate|credit|reimbursement)\b/i.test(lTier)) {
    return "MGMT_FEES";
  }
  if (/\b(?:carried\s+interest|incentive\s+(?:allocation|fees?)|performance\s+(?:allocation|fees?)|gp\s+carry)\b/i.test(lTier)) {
    return "CARRIED_INT";
  }
  if (/^(?:less\s*:?\s*)?(?:total\s+|partner\s+|capital\s+|fund\s+|period\s+)?distributions?(?:\s+to\s+partners?)?$/i.test(lTier)) {
    return "DISTRIBUTIONS";
  }
  if (
    activeSection === "PCAP" &&
    /\b(?:fx|foreign\s+(?:currency|exchange)|translation|other\s+(?:adjustments?|changes?|expenses?)|fx\s*\/?\s*other)\b/i.test(lTier)
  ) {
    return "NAV_FX_OTHER";
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: FundNavCellRef;
}

function findHeaderRowAndPeriods(sheet: XlsxSheetModel): {
  headerRow: number;
  periodCols: Array<{ col: number; label: string }>;
  labelCol: number;
} | null {
  const maxScanRows = Math.min(sheet.rowCount, 12);
  let bestRow = -1;
  let bestPeriods: Array<{ col: number; label: string }> = [];
  let bestLabelCol = 0;

  for (let r = 0; r < maxScanRows; r++) {
    const periods: Array<{ col: number; label: string }> = [];
    // RT51-18: Scan up to 64 columns (15+ years of quarterly fund histories!)
    for (let c = 0; c < Math.min(sheet.colCount, 64); c++) {
      const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
      if (!cell) continue;
      const raw = cell.evaluatedValue ?? cell.cachedValue;
      const text =
        typeof raw === "string"
          ? raw.trim()
          : typeof raw === "number" && Number.isInteger(raw) && raw >= 1990 && raw <= 2099
            ? String(raw)
            : "";
      if (!text) continue;
      if (parseFundPeriodOrder(text)) {
        periods.push({ col: c, label: text });
      }
    }
    if (periods.length > bestPeriods.length) {
      bestRow = r;
      bestPeriods = periods;
      const firstPeriodCol = periods[0]!.col;
      if (firstPeriodCol <= 0) {
        bestLabelCol = 1;
      } else {
        let bestCol = 0;
        let bestCount = -1;
        for (let lc = 0; lc < firstPeriodCol; lc++) {
          let cnt = 0;
          for (let rr = r + 1; rr < Math.min(sheet.rowCount, r + 50); rr++) {
            const c = sheet.cells.get(`${colIdxToLetters(lc)}${rr + 1}`);
            const v = c?.evaluatedValue ?? c?.cachedValue;
            if (typeof v === "string" && v.trim().length > 1) cnt++;
          }
          if (cnt > bestCount) {
            bestCount = cnt;
            bestCol = lc;
          }
        }
        bestLabelCol = bestCol;
      }
    }
  }
  if (bestRow < 0 || bestPeriods.length === 0) return null;
  return { headerRow: bestRow, periodCols: bestPeriods, labelCol: bestLabelCol };
}

function emptyReport(sourceName: string, currency: string, warnings: string[]): FundNavAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 946 / ILPA",
      periodCount: 0,
      hasNavRollforward: false,
      hasCommitmentSchedule: false,
      hasMultiples: false,
      hasWaterfall: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runFundNavAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: FundNavAuditOptions,
): FundNavAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: FundNavAuditCheck[] = [];
  const schedule: FundNavPeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<FundNavAuditCheck, "id">) => {
    checks.push({ id: `FUND-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasNavRollforward = false;
  let hasCommitmentSchedule = false;
  let hasMultiples = false;
  let hasWaterfall = false;
  let hasAnyIfrs = false;
  let hasAnyGaap = false;
  let primaryCurrency: string | null = opts?.currency?.toUpperCase() ?? null;
  let primarySheetName: string | null = null;
  const seenCurrencies = new Set<string>();

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    const bannerParts: string[] = [sheet.name];
    for (let r = 0; r <= Math.min(sheet.rowCount - 1, headerInfo.headerRow); r++) {
      for (let c = 0; c < Math.min(sheet.colCount, 12); c++) {
        const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
        if (!cell) continue;
        const v = cell.evaluatedValue ?? cell.cachedValue;
        if (typeof v === "string" && v.trim()) bannerParts.push(v.trim());
      }
    }
    const bannerText = bannerParts.join(" ");
    const sheetContext = isFundNavContext(bannerText);

    const seenPeriodLabels = new Set<string>();
    const periodCols: Array<{ col: number; label: string }> = [];
    for (const pc of headerInfo.periodCols) {
      const normP = pc.label.toUpperCase();
      if (seenPeriodLabels.has(normP)) {
        warnings.push(`Sheet "${sheet.name}" has duplicate period column "${pc.label}" — keeping first occurrence.`);
        continue;
      }
      seenPeriodLabels.add(normP);
      periodCols.push(pc);
    }

    const matchedRows: Array<{ row: number; label: string; key: FundKey }> = [];
    const distinctKeys = new Set<FundKey>();
    const bannerHasPcap = /\b(?:partner(?:s'?|')?\s+capital|pcap\b|nav\s+rollforward)\b/i.test(bannerText);
    const bannerHasWf = /\b(?:distribution\s+waterfall|carry\s+waterfall)\b/i.test(bannerText);
    const bannerSecCount = (bannerHasPcap ? 1 : 0) + (bannerHasWf ? 1 : 0);
    let activeSection: ActiveFundSection = bannerSecCount === 1 ? (bannerHasWf ? "WATERFALL" : "PCAP") : undefined;

    let consecutiveBlanks = 0;
    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      const lbl = lblCell ? String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim() : "";
      if (!lbl) {
        // RT51-07: Do NOT wipe activeSection on a single blank formatting row (only reset on >= 2 consecutive blanks)!
        consecutiveBlanks++;
        if (consecutiveBlanks >= 2) activeSection = undefined;
        continue;
      }
      consecutiveBlanks = 0;

      // RT51-07: Only allow section header switch when the row has NO numeric period values (prevents data rows from hijacking activeSection!)
      const rowHasNumericData = periodCols.some((pc) => {
        const c = sheet.cells.get(`${colIdxToLetters(pc.col)}${r + 1}`);
        return cellNumericValue(c) !== null || cellErrorCode(c) !== null;
      });
      if (!rowHasNumericData) {
        if (/\b(?:distribution\s+waterfall|waterfall\s+tiers?|carry\s+waterfall)\b/i.test(lbl)) {
          activeSection = "WATERFALL";
        } else if (/\b(?:partner(?:s'?|')?\s+capital|pcap\b|nav\s+rollforward|net\s+asset\s+value\s+rollforward)\b/i.test(lbl)) {
          activeSection = "PCAP";
        } else if (/\b(?:commitment\s+(?:schedule|rollforward)|unfunded\s+commitments?)\b/i.test(lbl)) {
          activeSection = "COMMITMENT";
        } else if (/\b(?:ilpa\s+multiples?|performance\s+multiples?|fund\s+returns?)\b/i.test(lbl)) {
          activeSection = "MULTIPLES";
        }
      }

      const key = classifyFundNavRow(lbl, activeSection);
      if (key) {
        if (key === "BEG_NAV" || key === "END_NAV") activeSection = "PCAP";
        else if (key === "WF_ROC" || key === "WF_PREF" || key === "WF_CATCHUP") activeSection = "WATERFALL";
        matchedRows.push({ row: r, label: lbl, key });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("BEG_NAV") ||
      distinctKeys.has("END_NAV") ||
      distinctKeys.has("TOTAL_COMMITMENTS") ||
      distinctKeys.has("END_UNFUNDED") ||
      distinctKeys.has("TVPI") ||
      distinctKeys.has("DPI") ||
      distinctKeys.has("WF_TOTAL_DIST");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetScale = inferScaleFromText(bannerText);
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetIfrs = isIfrsFundContext(bannerText);
    const sheetGaap = isUsGaapFundContext(bannerText);
    if (sheetIfrs && !sheetGaap) hasAnyIfrs = true;
    else if (sheetIfrs && sheetGaap) {
      hasAnyIfrs = true;
      hasAnyGaap = true;
    } else {
      hasAnyGaap = true;
    }
    const stdTag = sheetIfrs && !sheetGaap ? "IFRS 10" : "ASC 946";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * sheetScale, 1);
    const tolFor = (exp: number, act: number) => Math.max(moneyTol, 1e-9 * Math.max(1, sheetScale, Math.abs(exp), Math.abs(act)));
    // RT51-15: Tight half-step rounding tolerance for 2-decimal ILPA multiples (e.g., 1.85x -> ±0.0055x)!
    const multTol = 0.0055;
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; colIdx: number; m: Map<FundKey, ExtractedCell>; errKeys: Set<FundKey> }> = [];
    for (let pcIdx = 0; pcIdx < periodCols.length; pcIdx++) {
      const pc = periodCols[pcIdx]!;
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<FundKey, ExtractedCell>();
      const errKeys = new Set<FundKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "FUND_EVAL_ERROR",
            accountKey: `${mr.key}_ERR`,
            sheet: sheet.name,
            period,
            title: `Formula Error (${err}) on ${mr.label} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts affected fund checks.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }
        const rawNum = cellNumericValue(cell);
        if (rawNum === null) continue;
        const rawVal = cell.evaluatedValue ?? cell.cachedValue;
        const isExplicitPct = Boolean(cell.isPercentFmt) || (typeof rawVal === "string" && rawVal.includes("%"));
        let val: number;
        if (MULTIPLE_KEYS.has(mr.key)) {
          val = rawNum;
        } else if (RATE_KEYS.has(mr.key)) {
          // RT51-13: Unformatted literal `1` on Management Fee Rate is almost certainly 1% (0.01) — normalize & warn on ambiguity!
          if (!isExplicitPct && mr.key === "MGMT_FEE_RATE" && rawNum >= 0.5 && rawNum <= 10) {
            val = rawNum / 100;
            if (Math.abs(rawNum - 1) < 1e-9) {
              warnings.push(`Sheet "${sheet.name}" (${period}): unformatted Management Fee Rate "1" interpreted as 1.00% (format cell as % to remove ambiguity).`);
            }
          } else {
            val = !isExplicitPct && Math.abs(rawNum) > 1 ? rawNum / 100 : rawNum;
          }
        } else {
          const localScale = inferScaleFromText(mr.label);
          val = rawNum * (localScale !== 1 ? localScale : sheetScale);
        }
        if (m.has(mr.key)) {
          warnings.push(`Sheet "${sheet.name}" (${period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        m.set(mr.key, {
          value: val,
          rawValue: rawNum,
          label: mr.label,
          ref: { sheet: sheet.name, address: addr, label: mr.label },
        });
      }
      periodSnapshots.push({ period, colIdx: pcIdx, m, errKeys });
    }

    // RT51-08: Total-order chronological carryforward maps supporting Quarterly dates (3/31->6/30->9/30->12/31), Monthly dates & Annual dates!
    const chronoSnapshots = [...periodSnapshots].sort((a, b) => {
      const pa = parseFundPeriodOrder(a.period);
      const pb = parseFundPeriodOrder(b.period);
      const ga = pa?.granularity ?? "";
      const gb = pb?.granularity ?? "";
      if (ga !== gb) return ga < gb ? -1 : 1;
      if (pa && pb && pa.endSortKey !== pb.endSortKey) return pa.endSortKey - pb.endSortKey;
      return a.colIdx - b.colIdx;
    });
    // Infer calendar-date cadence (1=monthly, 3=quarterly, 6=semi-annual, 12=annual) when CAL_DATE columns exist
    const calMonthDiffs: number[] = [];
    for (let i = 1; i < chronoSnapshots.length; i++) {
      const pp = parseFundPeriodOrder(chronoSnapshots[i - 1]!.period);
      const cp = parseFundPeriodOrder(chronoSnapshots[i]!.period);
      if (pp?.granularity === "CAL_DATE" && cp?.granularity === "CAL_DATE" && pp.calendarMonthIndex !== undefined && cp.calendarMonthIndex !== undefined) {
        const diff = cp.calendarMonthIndex - pp.calendarMonthIndex;
        if (diff === 1 || diff === 3 || diff === 6 || diff === 12) calMonthDiffs.push(diff);
      }
    }
    const inferredCalStep = calMonthDiffs.length > 0 ? Math.min(...calMonthDiffs) : 12;
    const prevNavByPeriod = new Map<string, { period: string; val: number; ref: FundNavCellRef }>();
    const prevUnfByPeriod = new Map<string, { period: string; val: number; ref: FundNavCellRef }>();
    for (let i = 1; i < chronoSnapshots.length; i++) {
      const prev = chronoSnapshots[i - 1]!;
      const cur = chronoSnapshots[i]!;
      const pp = parseFundPeriodOrder(prev.period);
      const cp = parseFundPeriodOrder(cur.period);
      const isConsecutive =
        pp &&
        cp &&
        pp.granularity === cp.granularity &&
        (pp.granularity === "CAL_DATE"
          ? pp.calendarMonthIndex !== undefined &&
            cp.calendarMonthIndex !== undefined &&
            cp.calendarMonthIndex - pp.calendarMonthIndex === inferredCalStep
          : cp.seq === pp.seq + 1);
      if (isConsecutive) {
        const pNav = prev.m.get("END_NAV");
        if (pNav && !prev.errKeys.has("END_NAV")) prevNavByPeriod.set(cur.period, { period: prev.period, val: pNav.value, ref: pNav.ref });
        const pUnf = prev.m.get("END_UNFUNDED");
        if (pUnf && !prev.errKeys.has("END_UNFUNDED")) prevUnfByPeriod.set(cur.period, { period: prev.period, val: pUnf.value, ref: pUnf.ref });
      }
    }

    const isBannerTotalFund = /\b(?:total\s+fund|consolidated\s+fund|lp\s*(?:\+|and|&)\s*gp)\b/i.test(bannerText);

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: FundKey[]) => keys.some((k) => errKeys.has(k));
      const parsedP = parseFundPeriodOrder(period);
      // RT51-03: Derive periodsPerYear from period granularity or inferred CAL_DATE cadence!
      const periodsPerYear =
        parsedP?.granularity === "CAL_DATE"
          ? inferredCalStep === 1
            ? 12
            : inferredCalStep === 3
              ? 4
              : inferredCalStep === 6
                ? 2
                : 1
          : parsedP?.periodsPerYear ?? 1;

      const begNav = m.get("BEG_NAV");
      const capCalls = m.get("CAP_CALLS");
      const dist = m.get("DISTRIBUTIONS");
      const nii = m.get("NII");
      const realizedGl = m.get("REALIZED_GL");
      const unrealizedGl = m.get("UNREALIZED_GL");
      const mgmtFees = m.get("MGMT_FEES");
      const carry = m.get("CARRIED_INT");
      const fxOther = m.get("NAV_FX_OTHER");
      const endNav = m.get("END_NAV");
      const lpEndNav = m.get("LP_END_NAV");
      const gpEndNav = m.get("GP_END_NAV");

      const totalCommit = m.get("TOTAL_COMMITMENTS");
      const cumPaidIn = m.get("CUM_PAID_IN");
      const cumDist = m.get("CUM_DIST");
      const recallable = m.get("RECALLABLE_DIST");
      const begUnf = m.get("BEG_UNFUNDED");
      const endUnf = m.get("END_UNFUNDED");

      const dpi = m.get("DPI");
      const rvpi = m.get("RVPI");
      const tvpi = m.get("TVPI");
      const netIrr = m.get("NET_IRR");
      const grossIrr = m.get("GROSS_IRR");

      const wfRoc = m.get("WF_ROC");
      const wfPref = m.get("WF_PREF");
      const wfCatchup = m.get("WF_CATCHUP");
      const wfCarry = m.get("WF_CARRY");
      const wfLpRes = m.get("WF_LP_RESIDUAL");
      const wfTotal = m.get("WF_TOTAL_DIST");
      const mgmtFeeRate = m.get("MGMT_FEE_RATE");
      const feeBasis = m.get("FEE_BASIS");

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        begNav: begNav?.value,
        capitalCalls: capCalls?.value,
        distributions: dist?.value,
        netInvestmentIncome: nii?.value,
        netRealizedGainLoss: realizedGl?.value,
        netUnrealizedGainLoss: unrealizedGl?.value,
        managementFees: mgmtFees?.value,
        carriedInterest: carry?.value,
        navFxOther: fxOther?.value,
        endNav: endNav?.value,
        lpEndNav: lpEndNav?.value,
        gpEndNav: gpEndNav?.value,
        totalCommitments: totalCommit?.value,
        cumulativePaidIn: cumPaidIn?.value,
        cumulativeDistributions: cumDist?.value,
        recallableDistributions: recallable?.value,
        begUnfundedCommitment: begUnf?.value,
        endUnfundedCommitment: endUnf?.value,
        reportedDpi: dpi?.value,
        reportedRvpi: rvpi?.value,
        reportedTvpi: tvpi?.value,
        reportedNetIrr: netIrr?.value,
        reportedGrossIrr: grossIrr?.value,
        waterfallRoc: wfRoc?.value,
        waterfallPrefReturn: wfPref?.value,
        waterfallGpCatchup: wfCatchup?.value,
        waterfallCarrySplit: wfCarry?.value,
        waterfallLpResidual: wfLpRes?.value,
        waterfallTotalDist: wfTotal?.value,
        managementFeeRate: mgmtFeeRate?.value,
        feeBasisCapital: feeBasis?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // RT51-13: Tight domain-bound guards (never masked by large materiality!)
      const checkNonNeg = (cell: ExtractedCell | undefined, key: FundKey, kind: FundNavCheckKind, name: string, isRateOrMult = false) => {
        const domTol = isRateOrMult ? 1e-6 : Math.min(moneyTol, 1);
        if (!hasErr(key) && cell && cell.value < -domTol) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: isRateOrMult ? ">= 0" : `>= ${zeroCcy}`,
            formattedActual: isRateOrMult ? (key === "MGMT_FEE_RATE" ? fmtPct(cell.value) : fmtMult(cell.value)) : fmtCurrency(cell.value, sheetCurrency),
            detail: `${name} cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };

      checkNonNeg(totalCommit, "TOTAL_COMMITMENTS", "FUND_COMMITMENT_PROOF", "Total Committed Capital");
      checkNonNeg(cumPaidIn, "CUM_PAID_IN", "FUND_COMMITMENT_PROOF", "Cumulative Paid-In Capital");
      checkNonNeg(endUnf, "END_UNFUNDED", "FUND_COMMITMENT_PROOF", "Ending Unfunded Commitment");
      checkNonNeg(begUnf, "BEG_UNFUNDED", "FUND_COMMITMENT_PROOF", "Beginning Unfunded Commitment");
      checkNonNeg(dpi, "DPI", "FUND_MULTIPLES_PROOF", "DPI Multiple", true);
      checkNonNeg(mgmtFeeRate, "MGMT_FEE_RATE", "FUND_WATERFALL_FEE_PROOF", "Management Fee Rate", true);
      if (!endNav || endNav.value >= -1) {
        checkNonNeg(rvpi, "RVPI", "FUND_MULTIPLES_PROOF", "RVPI Multiple", true);
        checkNonNeg(tvpi, "TVPI", "FUND_MULTIPLES_PROOF", "TVPI Multiple", true);
      }

      // RT51-02: Detect outflow sign convention once per period (negative-in-parens vs positive-presented outflows) — preserve carry clawback credits & fee rebates!
      const negOutflowMode =
        (dist !== undefined && dist.value < 0) ||
        (mgmtFees !== undefined && mgmtFees.value < 0 && !(dist !== undefined && dist.value > 0));
      const signedDistDeduction = dist ? (negOutflowMode ? -dist.value : dist.value) : 0;
      const signedFeeDeduction = mgmtFees ? (negOutflowMode ? -mgmtFees.value : mgmtFees.value) : 0;
      const signedCarryDeduction = carry ? (negOutflowMode ? -carry.value : carry.value) : 0;
      const signedCapCalls = capCalls ? capCalls.value : 0; // preserves negative contribution refunds!

      // ── CHECK 1: Partner Capital Account (PCAP) / Fund NAV Rollforward Proof (RT51-01 + RT51-02) ──
      if (
        !hasErr("BEG_NAV", "CAP_CALLS", "DISTRIBUTIONS", "NII", "REALIZED_GL", "UNREALIZED_GL", "MGMT_FEES", "CARRIED_INT", "NAV_FX_OTHER", "END_NAV") &&
        begNav &&
        endNav &&
        (capCalls || dist || nii || realizedGl || unrealizedGl || mgmtFees || carry || fxOther)
      ) {
        hasNavRollforward = true;
        const isTotalFund = Boolean(lpEndNav && gpEndNav) || isBannerTotalFund;
        const baseNav =
          begNav.value +
          signedCapCalls -
          signedDistDeduction +
          (nii?.value ?? 0) +
          (realizedGl?.value ?? 0) +
          (unrealizedGl?.value ?? 0) +
          (fxOther?.value ?? 0);

        const candStand = baseNav - signedFeeDeduction - signedCarryDeduction;
        const candTotalFund = baseNav - signedFeeDeduction; // Total Fund: carry is internal LP->GP reallocation (0 net fund impact)
        const candNiiNet = baseNav - signedCarryDeduction; // ASC 946-220-45-3: NII already net of management fees
        const candTotalNiiNet = baseNav; // Both Total Fund reallocation AND NII already net of management fees

        const candidates: Array<{ exp: number; note: string }> = [{ exp: candStand, note: "standalone fees & carry" }];
        if (isTotalFund && carry) {
          candidates.push({ exp: candTotalFund, note: "Total Fund PCAP (carried interest is internal LP→GP reallocation)" });
        }
        if (nii && mgmtFees) {
          candidates.push({ exp: candNiiNet, note: "ASC 946-220-45-3 (Net Investment Income already net of management fees)" });
        }
        if (isTotalFund && carry && nii && mgmtFees) {
          candidates.push({ exp: candTotalNiiNet, note: "Total Fund PCAP + NII already net of management fees" });
        }

        const matched = candidates.find((c) => Math.abs(endNav.value - c.exp) <= tolFor(c.exp, endNav.value));
        const primaryCand = isTotalFund && carry && nii && mgmtFees
          ? candidates[candidates.length - 1]!
          : isTotalFund && carry
            ? candidates[1]!
            : candidates[0]!;
        const chosen = matched ?? primaryCand;
        const ok = Boolean(matched);
        pushCheck({
          kind: "FUND_NAV_ROLLFORWARD_PROOF",
          accountKey: "FUND_PCAP_NAV_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Partner Capital Account / NAV Rollforward Proof (${period})` : `${stdTag} Partner Capital Account / NAV Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: chosen.exp,
          actualValue: endNav.value,
          formattedExpected: fmtCurrency(chosen.exp, sheetCurrency),
          formattedActual: fmtCurrency(endNav.value, sheetCurrency),
          detail: ok
            ? `Beg NAV (${fmtCurrency(begNav.value, sheetCurrency)}) + Calls (${fmtCurrency(signedCapCalls, sheetCurrency)}) − Distributions (${fmtCurrency(signedDistDeduction, sheetCurrency)}) + P&L/Marks ties to End NAV (${fmtCurrency(endNav.value, sheetCurrency)}) [${chosen.note}].`
            : `Expected Ending NAV ${fmtCurrency(chosen.exp, sheetCurrency)} (${chosen.note}), but schedule reports ${fmtCurrency(endNav.value, sheetCurrency)}.`,
          refs: [begNav.ref, capCalls?.ref, dist?.ref, nii?.ref, realizedGl?.ref, unrealizedGl?.ref, mgmtFees?.ref, carry?.ref, fxOther?.ref, endNav.ref].filter(
            (x): x is FundNavCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 2: LP + GP Ending NAV === Total Fund Ending NAV ──
      if (!hasErr("LP_END_NAV", "GP_END_NAV", "END_NAV") && lpEndNav && gpEndNav && endNav) {
        hasNavRollforward = true;
        const expTotal = lpEndNav.value + gpEndNav.value;
        const ok = Math.abs(endNav.value - expTotal) <= tolFor(expTotal, endNav.value);
        pushCheck({
          kind: "FUND_LP_GP_SPLIT_PROOF",
          accountKey: "FUND_LP_GP_NAV_SPLIT",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} LP + GP Capital Split Proof (${period})` : `${stdTag} LP + GP Capital Split Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTotal,
          actualValue: endNav.value,
          formattedExpected: fmtCurrency(expTotal, sheetCurrency),
          formattedActual: fmtCurrency(endNav.value, sheetCurrency),
          detail: ok
            ? `LP Ending NAV (${fmtCurrency(lpEndNav.value, sheetCurrency)}) + GP Ending NAV (${fmtCurrency(gpEndNav.value, sheetCurrency)}) ties to Total Fund NAV (${fmtCurrency(endNav.value, sheetCurrency)}).`
            : `LP + GP Ending NAV (${fmtCurrency(expTotal, sheetCurrency)}) does not tie to Total Fund NAV (${fmtCurrency(endNav.value, sheetCurrency)}).`,
          refs: [lpEndNav.ref, gpEndNav.ref, endNav.ref],
        });
      }

      // ── CHECK 3: Unfunded Capital Commitment Proofs (ILPA) ──
      if (
        !hasErr("TOTAL_COMMITMENTS", "CUM_PAID_IN", "RECALLABLE_DIST", "END_UNFUNDED") &&
        totalCommit &&
        cumPaidIn &&
        endUnf &&
        totalCommit.value >= 0 &&
        cumPaidIn.value >= 0 &&
        endUnf.value >= 0
      ) {
        hasCommitmentSchedule = true;
        const expUnf = totalCommit.value - cumPaidIn.value + Math.abs(recallable?.value ?? 0);
        const ok = Math.abs(endUnf.value - expUnf) <= tolFor(expUnf, endUnf.value);
        pushCheck({
          kind: "FUND_COMMITMENT_PROOF",
          accountKey: "FUND_UNFUNDED_COMMITMENT_TIE",
          sheet: sheet.name,
          period,
          title: ok ? `ILPA Unfunded Capital Commitment Proof (${period})` : `ILPA Unfunded Capital Commitment Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expUnf,
          actualValue: endUnf.value,
          formattedExpected: fmtCurrency(expUnf, sheetCurrency),
          formattedActual: fmtCurrency(endUnf.value, sheetCurrency),
          detail: ok
            ? `Total Commitments (${fmtCurrency(totalCommit.value, sheetCurrency)}) − Paid-In Capital (${fmtCurrency(cumPaidIn.value, sheetCurrency)})${recallable ? ` + Recallable (${fmtCurrency(Math.abs(recallable.value), sheetCurrency)})` : ""} ties to Unfunded Commitments (${fmtCurrency(endUnf.value, sheetCurrency)}).`
            : `Expected Unfunded Commitment ${fmtCurrency(expUnf, sheetCurrency)}, but schedule reports ${fmtCurrency(endUnf.value, sheetCurrency)}.`,
          refs: [totalCommit.ref, cumPaidIn.ref, recallable?.ref, endUnf.ref].filter((x): x is FundNavCellRef => Boolean(x)),
        });
      }
      if (
        !hasErr("BEG_UNFUNDED", "CAP_CALLS", "RECALLABLE_DIST", "END_UNFUNDED") &&
        begUnf &&
        capCalls &&
        endUnf &&
        begUnf.value >= 0 &&
        endUnf.value >= 0
      ) {
        hasCommitmentSchedule = true;
        const expEndUnf = begUnf.value - Math.abs(capCalls.value) + Math.abs(recallable?.value ?? 0);
        const ok = Math.abs(endUnf.value - expEndUnf) <= tolFor(expEndUnf, endUnf.value);
        pushCheck({
          kind: "FUND_COMMITMENT_PROOF",
          accountKey: "FUND_UNFUNDED_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `Unfunded Commitment Period Rollforward Proof (${period})` : `Unfunded Commitment Period Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndUnf,
          actualValue: endUnf.value,
          formattedExpected: fmtCurrency(expEndUnf, sheetCurrency),
          formattedActual: fmtCurrency(endUnf.value, sheetCurrency),
          detail: ok
            ? `Beg Unfunded (${fmtCurrency(begUnf.value, sheetCurrency)}) − Capital Calls (${fmtCurrency(Math.abs(capCalls.value), sheetCurrency)})${recallable ? ` + Recallable (${fmtCurrency(Math.abs(recallable.value), sheetCurrency)})` : ""} ties to End Unfunded (${fmtCurrency(endUnf.value, sheetCurrency)}).`
            : `Expected Ending Unfunded Commitment ${fmtCurrency(expEndUnf, sheetCurrency)}, but schedule reports ${fmtCurrency(endUnf.value, sheetCurrency)}.`,
          refs: [begUnf.ref, capCalls.ref, recallable?.ref, endUnf.ref].filter((x): x is FundNavCellRef => Boolean(x)),
        });
      }

      // ── CHECK 4: ILPA / CFA Performance Multiples (DPI, RVPI, TVPI) ──
      const calcDpi =
        !hasErr("CUM_DIST", "CUM_PAID_IN") && cumDist && cumPaidIn && cumPaidIn.value > moneyTol
          ? Math.abs(cumDist.value) / cumPaidIn.value
          : undefined;
      const calcRvpi =
        !hasErr("END_NAV", "CUM_PAID_IN") && endNav && cumPaidIn && cumPaidIn.value > moneyTol
          ? endNav.value / cumPaidIn.value
          : undefined;

      if (!hasErr("DPI", "CUM_DIST", "CUM_PAID_IN") && dpi && calcDpi !== undefined) {
        hasMultiples = true;
        const ok = Math.abs(dpi.value - calcDpi) <= multTol;
        pushCheck({
          kind: "FUND_MULTIPLES_PROOF",
          accountKey: "FUND_DPI_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `ILPA DPI (Distributions / Paid-In) Proof (${period})` : `ILPA DPI Multiple Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: calcDpi,
          actualValue: dpi.value,
          formattedExpected: fmtMult(calcDpi),
          formattedActual: fmtMult(dpi.value),
          detail: ok
            ? `Cumulative Distributions / Paid-In Capital (${fmtMult(calcDpi)}) ties to reported DPI (${fmtMult(dpi.value)}).`
            : `Expected DPI ${fmtMult(calcDpi)}, but schedule reports ${fmtMult(dpi.value)}.`,
          refs: [cumDist!.ref, cumPaidIn!.ref, dpi.ref],
        });
      }
      if (!hasErr("RVPI", "END_NAV", "CUM_PAID_IN") && rvpi && calcRvpi !== undefined) {
        hasMultiples = true;
        const ok = Math.abs(rvpi.value - calcRvpi) <= multTol;
        pushCheck({
          kind: "FUND_MULTIPLES_PROOF",
          accountKey: "FUND_RVPI_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `ILPA RVPI (Residual Value / Paid-In) Proof (${period})` : `ILPA RVPI Multiple Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: calcRvpi,
          actualValue: rvpi.value,
          formattedExpected: fmtMult(calcRvpi),
          formattedActual: fmtMult(rvpi.value),
          detail: ok
            ? `Ending NAV / Paid-In Capital (${fmtMult(calcRvpi)}) ties to reported RVPI (${fmtMult(rvpi.value)}).`
            : `Expected RVPI ${fmtMult(calcRvpi)}, but schedule reports ${fmtMult(rvpi.value)}.`,
          refs: [endNav!.ref, cumPaidIn!.ref, rvpi.ref],
        });
      }
      const dpiForTvpi = dpi ? dpi.value : calcDpi;
      const rvpiForTvpi = rvpi ? rvpi.value : calcRvpi;
      const tvpiFallbackErr = (!dpi && hasErr("CUM_DIST", "CUM_PAID_IN")) || (!rvpi && hasErr("END_NAV", "CUM_PAID_IN"));
      if (!hasErr("TVPI", "DPI", "RVPI") && !tvpiFallbackErr && tvpi && dpiForTvpi !== undefined && rvpiForTvpi !== undefined) {
        hasMultiples = true;
        const expTvpi = dpiForTvpi + rvpiForTvpi;
        const ok = Math.abs(tvpi.value - expTvpi) <= multTol;
        const tvpiRefs: FundNavCellRef[] = [
          ...(dpi ? [dpi.ref] : [cumDist?.ref, cumPaidIn?.ref].filter((x): x is FundNavCellRef => Boolean(x))),
          ...(rvpi ? [rvpi.ref] : [endNav?.ref, cumPaidIn?.ref].filter((x): x is FundNavCellRef => Boolean(x))),
          tvpi.ref,
        ];
        const uniqRefs = tvpiRefs.filter((r, i, a) => a.findIndex((x) => x.sheet === r.sheet && x.address === r.address) === i);
        pushCheck({
          kind: "FUND_MULTIPLES_PROOF",
          accountKey: "FUND_TVPI_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `ILPA TVPI (DPI + RVPI) Proof (${period})` : `ILPA TVPI Multiple Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTvpi,
          actualValue: tvpi.value,
          formattedExpected: fmtMult(expTvpi),
          formattedActual: fmtMult(tvpi.value),
          detail: ok
            ? `DPI (${fmtMult(dpiForTvpi)}) + RVPI (${fmtMult(rvpiForTvpi)}) ties to reported TVPI (${fmtMult(tvpi.value)}).`
            : `Expected TVPI ${fmtMult(expTvpi)}, but schedule reports ${fmtMult(tvpi.value)}.`,
          refs: uniqRefs,
        });
      }

      // ── CHECK 5A: American / European Distribution Waterfall Sum Proof (RT51-02 + RT51-14: signed sum & active target err gate!) ──
      const wfDistTarget = wfTotal ?? dist;
      const wfTargetErr = wfTotal ? hasErr("WF_TOTAL_DIST") : hasErr("DISTRIBUTIONS");
      if (
        !hasErr("WF_ROC", "WF_PREF", "WF_CATCHUP", "WF_CARRY", "WF_LP_RESIDUAL") &&
        !wfTargetErr &&
        wfDistTarget &&
        (wfRoc || wfPref || wfCatchup || wfCarry || wfLpRes)
      ) {
        hasWaterfall = true;
        // RT51-02: Preserve signed tier values (NEVER wrap individual tiers in Math.abs()!)
        const expWf =
          (wfRoc?.value ?? 0) +
          (wfPref?.value ?? 0) +
          (wfCatchup?.value ?? 0) +
          (wfCarry?.value ?? 0) +
          (wfLpRes?.value ?? 0);
        // Only flip target sign when falling back to negative-presented PCAP Distributions while waterfall tiers sum positive!
        const actWf = !wfTotal && wfDistTarget.value < 0 && expWf > 0 ? -wfDistTarget.value : wfDistTarget.value;
        const ok = Math.abs(actWf - expWf) <= tolFor(expWf, actWf);
        pushCheck({
          kind: "FUND_WATERFALL_FEE_PROOF",
          accountKey: "FUND_WATERFALL_SUM_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Distribution Waterfall Tiers Sum Proof (${period})` : `Distribution Waterfall Tiers Sum Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expWf,
          actualValue: actWf,
          formattedExpected: fmtCurrency(expWf, sheetCurrency),
          formattedActual: fmtCurrency(actWf, sheetCurrency),
          detail: ok
            ? `ROC + Preferred Return + GP Catch-Up + Carried Interest + LP Residual (${fmtCurrency(expWf, sheetCurrency)}) ties to Total Distributions (${fmtCurrency(actWf, sheetCurrency)}).`
            : `Waterfall tiers sum to ${fmtCurrency(expWf, sheetCurrency)}, which does not tie to Total Distributions (${fmtCurrency(actWf, sheetCurrency)}).`,
          refs: [wfRoc?.ref, wfPref?.ref, wfCatchup?.ref, wfCarry?.ref, wfLpRes?.ref, wfDistTarget.ref].filter(
            (x): x is FundNavCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 5B: Management Fee Basis × Rate Proof (RT51-03 + RT51-14: scale annual rate by periodsPerYear & active basis err gate!) ──
      const effFeeBasis = feeBasis ?? totalCommit;
      const feeBasisErr = feeBasis ? hasErr("FEE_BASIS") : hasErr("TOTAL_COMMITMENTS");
      if (!hasErr("MGMT_FEES", "MGMT_FEE_RATE") && !feeBasisErr && mgmtFees && mgmtFeeRate && mgmtFeeRate.value >= 0 && effFeeBasis && effFeeBasis.value > moneyTol) {
        hasWaterfall = true;
        const expFee = (effFeeBasis.value * mgmtFeeRate.value) / periodsPerYear;
        const actFee = signedFeeDeduction;
        const ok = Math.abs(actFee - expFee) <= tolFor(expFee, actFee);
        pushCheck({
          kind: "FUND_WATERFALL_FEE_PROOF",
          accountKey: "FUND_MGMT_FEE_RATE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Management Fee Basis × Rate Proof (${period})` : `Management Fee Calculation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expFee,
          actualValue: actFee,
          formattedExpected: fmtCurrency(expFee, sheetCurrency),
          formattedActual: fmtCurrency(actFee, sheetCurrency),
          detail: ok
            ? `Fee Basis (${fmtCurrency(effFeeBasis.value, sheetCurrency)}) × Annual Rate (${fmtPct(mgmtFeeRate.value)})${periodsPerYear > 1 ? ` ÷ ${periodsPerYear}` : ""} ties to Management Fees (${fmtCurrency(actFee, sheetCurrency)}).`
            : `Expected Management Fees ${fmtCurrency(expFee, sheetCurrency)}${periodsPerYear > 1 ? ` (annual rate ÷ ${periodsPerYear})` : ""}, but schedule reports ${fmtCurrency(actFee, sheetCurrency)}.`,
          refs: [effFeeBasis.ref, mgmtFeeRate.ref, mgmtFees.ref],
        });
      }

      // ── CHECK 6: Chronological Opening Carryforwards (NAV & Unfunded Commitment) ──
      const prevNav = prevNavByPeriod.get(period);
      if (prevNav && begNav && !hasErr("BEG_NAV")) {
        hasNavRollforward = true;
        const ok = Math.abs(begNav.value - prevNav.val) <= tolFor(prevNav.val, begNav.value);
        pushCheck({
          kind: "FUND_NAV_ROLLFORWARD_PROOF",
          accountKey: "FUND_NAV_CARRYFORWARD",
          sheet: sheet.name,
          period,
          priorPeriod: prevNav.period,
          title: ok ? `Partner Capital / NAV Carryforward Proof (${prevNav.period} -> ${period})` : `Partner Capital / NAV Carryforward Break (${prevNav.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevNav.val,
          actualValue: begNav.value,
          formattedExpected: fmtCurrency(prevNav.val, sheetCurrency),
          formattedActual: fmtCurrency(begNav.value, sheetCurrency),
          detail: ok
            ? `Beginning NAV (${fmtCurrency(begNav.value, sheetCurrency)}) ties to prior Ending NAV (${prevNav.period}).`
            : `Beginning NAV (${fmtCurrency(begNav.value, sheetCurrency)}) does not match prior Ending NAV (${fmtCurrency(prevNav.val, sheetCurrency)}).`,
          refs: [prevNav.ref, begNav.ref],
        });
      }
      const prevUnf = prevUnfByPeriod.get(period);
      if (prevUnf && begUnf && !hasErr("BEG_UNFUNDED")) {
        hasCommitmentSchedule = true;
        const ok = Math.abs(begUnf.value - prevUnf.val) <= tolFor(prevUnf.val, begUnf.value);
        pushCheck({
          kind: "FUND_COMMITMENT_PROOF",
          accountKey: "FUND_UNFUNDED_CARRYFORWARD",
          sheet: sheet.name,
          period,
          priorPeriod: prevUnf.period,
          title: ok ? `Unfunded Commitment Carryforward Proof (${prevUnf.period} -> ${period})` : `Unfunded Commitment Carryforward Break (${prevUnf.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevUnf.val,
          actualValue: begUnf.value,
          formattedExpected: fmtCurrency(prevUnf.val, sheetCurrency),
          formattedActual: fmtCurrency(begUnf.value, sheetCurrency),
          detail: ok
            ? `Beginning Unfunded Commitment (${fmtCurrency(begUnf.value, sheetCurrency)}) ties to prior Ending balance (${prevUnf.period}).`
            : `Beginning Unfunded Commitment (${fmtCurrency(begUnf.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevUnf.val, sheetCurrency)}).`,
          refs: [prevUnf.ref, begUnf.ref],
        });
      }

      // ── CHECK 7: Institutional LP / GP Risk Watches (AMBER — all independent!) ──
      const effTvpi = tvpi?.value ?? (dpiForTvpi !== undefined && rvpiForTvpi !== undefined ? dpiForTvpi + rvpiForTvpi : undefined);
      const effRvpi = rvpi?.value ?? calcRvpi;

      // 7A. High Unrealized Paper-Gain Concentration Watch (RVPI / TVPI > 75% when TVPI >= 1.5x)
      if (!hasErr("TVPI", "RVPI") && effTvpi !== undefined && effRvpi !== undefined && effTvpi >= 1.5 && effRvpi / effTvpi > 0.75) {
        hasMultiples = true;
        const unrShare = effRvpi / effTvpi;
        pushCheck({
          kind: "FUND_LP_RISK_WATCH",
          accountKey: "FUND_PAPER_GAIN_WATCH",
          sheet: sheet.name,
          period,
          title: `High Unrealized Paper-Gain Concentration Watch (${fmtPct(unrShare)} RVPI/TVPI) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0.75,
          actualValue: unrShare,
          formattedExpected: "<= 75.00% Unrealized",
          formattedActual: fmtPct(unrShare),
          detail: `${fmtPct(unrShare)} of fund TVPI (${fmtMult(effTvpi)}) remains unrealized (RVPI ${fmtMult(effRvpi)}) — review Level 3 valuation marks and DPI liquidity path.`,
          refs: [rvpi?.ref, tvpi?.ref, endNav?.ref].filter((x): x is FundNavCellRef => Boolean(x)),
        });
      }

      // 7B. Elevated Management Fee Drag Watch (RT51-03: Annualized Management Fees / Committed Capital > 2.5%)
      if (!hasErr("MGMT_FEES", "TOTAL_COMMITMENTS") && mgmtFees && totalCommit && totalCommit.value > moneyTol && signedFeeDeduction > 0) {
        const feePct = (signedFeeDeduction * periodsPerYear) / totalCommit.value;
        if (feePct > 0.025 + 1e-6) {
          hasWaterfall = true;
          pushCheck({
            kind: "FUND_LP_RISK_WATCH",
            accountKey: "FUND_FEE_DRAG_WATCH",
            sheet: sheet.name,
            period,
            title: `Elevated Management Fee Drag Watch (${fmtPct(feePct)} annualized of Commitments) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.025,
            actualValue: feePct,
            formattedExpected: "<= 2.50% Annualized",
            formattedActual: fmtPct(feePct),
            detail: `Management Fees (${fmtCurrency(signedFeeDeduction, sheetCurrency)}${periodsPerYear > 1 ? ` × ${periodsPerYear} annualized` : ""}) equal ${fmtPct(feePct)} of Total Committed Capital — exceeds 2.5% institutional LPA cap.`,
            refs: [mgmtFees.ref, totalCommit.ref],
          });
        }
      }

      // 7C. Underwater Fund / J-Curve Watch (TVPI < 1.0x)
      if (!hasErr("TVPI") && effTvpi !== undefined && effTvpi < 1.0 - 1e-6) {
        hasMultiples = true;
        pushCheck({
          kind: "FUND_LP_RISK_WATCH",
          accountKey: "FUND_UNDERWATER_TVPI_WATCH",
          sheet: sheet.name,
          period,
          title: `Underwater Fund Valuation Watch — TVPI ${fmtMult(effTvpi)} < 1.00x (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 1.0,
          actualValue: effTvpi,
          formattedExpected: ">= 1.00x TVPI",
          formattedActual: fmtMult(effTvpi),
          detail: `Fund TVPI of ${fmtMult(effTvpi)} is below paid-in capital (1.00x) — monitor portfolio impairment and GP clawback provisions.`,
          refs: [tvpi?.ref, endNav?.ref, cumPaidIn?.ref].filter((x): x is FundNavCellRef => Boolean(x)),
        });
      }

      // 7D. GP Carried Interest Clawback Exposure Watch (RT51-02: Signed max(carryCharge, wfCarryCharge) > 0 while TVPI < 1.0x — never triggers on negative carry reversals!)
      const wfCarryCharge = wfCarry ? wfCarry.value : 0;
      const effCarry = Math.max(signedCarryDeduction, wfCarryCharge);
      if (!hasErr("CARRIED_INT", "WF_CARRY", "TVPI") && effCarry > moneyTol && effTvpi !== undefined && effTvpi < 1.0 - 1e-6) {
        hasWaterfall = true;
        pushCheck({
          kind: "FUND_LP_RISK_WATCH",
          accountKey: "FUND_GP_CLAWBACK_WATCH",
          sheet: sheet.name,
          period,
          title: `GP Carried Interest Clawback Exposure Watch (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0,
          actualValue: effCarry,
          formattedExpected: `${zeroCcy} Carry when TVPI < 1.00x`,
          formattedActual: fmtCurrency(effCarry, sheetCurrency),
          detail: `GP Carried Interest of ${fmtCurrency(effCarry, sheetCurrency)} is booked/distributed while fund TVPI is underwater (${fmtMult(effTvpi)}) — verify ASC 946 GP clawback receivable.`,
          refs: [carry?.ref, wfCarry?.ref, tvpi?.ref].filter((x): x is FundNavCellRef => Boolean(x)),
        });
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across fund NAV sheets (${Array.from(seenCurrencies).join(", ")}) — each sheet is audited in its native currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: FundNavAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IFRS 10 / ILPA"
      : hasAnyIfrs && hasAnyGaap
        ? "ASC 946 / IFRS 10"
        : "ASC 946 / ILPA";

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: FundNavPeriodSchedule) => T | undefined): { item: FundNavPeriodSchedule; val: T } | undefined => {
    const scan = (rows: FundNavPeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseFundPeriodOrder(s.period) }))
        .filter((x): x is { s: FundNavPeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseFundPeriodOrder> } => x.val !== undefined);
      if (candidates.length === 0) return undefined;
      // RT51-08: Sort pickLatest by actual chronological period-end date descending (so FY 2025 beats Q1 2024 and 2024-09-30 beats 2024-03-31)!
      candidates.sort((a, b) => {
        const ka = a.parsed?.endSortKey ?? -1;
        const kb = b.parsed?.endSortKey ?? -1;
        if (ka !== kb) return kb - ka;
        return b.idx - a.idx;
      });
      return { item: candidates[0]!.s, val: candidates[0]!.val };
    };
    return scan(primarySched) ?? scan(schedule);
  };

  const calcDpiOf = (s: FundNavPeriodSchedule) =>
    s.reportedDpi !== undefined
      ? s.reportedDpi
      : s.cumulativeDistributions !== undefined && s.cumulativePaidIn !== undefined && s.cumulativePaidIn > 0
        ? Math.abs(s.cumulativeDistributions) / s.cumulativePaidIn
        : undefined;
  const calcRvpiOf = (s: FundNavPeriodSchedule) =>
    s.reportedRvpi !== undefined
      ? s.reportedRvpi
      : s.endNav !== undefined && s.cumulativePaidIn !== undefined && s.cumulativePaidIn > 0
        ? s.endNav / s.cumulativePaidIn
        : undefined;
  const calcTvpiOf = (s: FundNavPeriodSchedule) => {
    if (s.reportedTvpi !== undefined) return s.reportedTvpi;
    const d = calcDpiOf(s);
    const r = calcRvpiOf(s);
    return d !== undefined && r !== undefined ? d + r : undefined;
  };

  const latestNav = pickLatest((s) => s.endNav);
  const latestTvpi = pickLatest(calcTvpiOf);
  const latestDpi = pickLatest(calcDpiOf);
  const latestRvpi = pickLatest(calcRvpiOf);
  const latestUnf = pickLatest((s) => s.endUnfundedCommitment);

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      hasNavRollforward,
      hasCommitmentSchedule,
      hasMultiples,
      hasWaterfall,
      latestEndNav: latestNav?.val,
      latestNavCurrency: latestNav?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestNavSheet: latestNav?.item.sheet,
      latestTvpi: latestTvpi?.val,
      latestDpi: latestDpi?.val,
      latestRvpi: latestRvpi?.val,
      latestMultiplesSheet: latestTvpi?.item.sheet ?? latestDpi?.item.sheet ?? latestRvpi?.item.sheet,
      latestUnfundedCommitment: latestUnf?.val,
      latestUnfundedCurrency: latestUnf?.item.currency ?? primaryCurrency ?? wbCurrency,
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
    .replace(/\|/g, "\\|");
}

export function buildFundNavAuditMemoMarkdown(
  report: FundNavAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 946 / IFRS 10 PE/VC Fund NAV Waterfall, Carried Interest & ILPA Multiples Audit Memo");
  lines.push("");
  lines.push(`- **Client / Fund:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestEndNav !== undefined) {
    lines.push(
      `- **Ending Fund NAV:** ${fmtCurrency(report.metrics.latestEndNav, report.metrics.latestNavCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestTvpi !== undefined) {
    lines.push(
      `- **ILPA Multiples:** TVPI ${fmtMult(report.metrics.latestTvpi)}${report.metrics.latestDpi !== undefined && report.metrics.latestRvpi !== undefined ? ` (DPI ${fmtMult(report.metrics.latestDpi)} + RVPI ${fmtMult(report.metrics.latestRvpi)})` : ""}`,
    );
  }
  if (report.metrics.latestUnfundedCommitment !== undefined) {
    lines.push(
      `- **Ending Unfunded Commitments:** ${fmtCurrency(report.metrics.latestUnfundedCommitment, report.metrics.latestUnfundedCurrency ?? report.currency)}`,
    );
  }
  lines.push("");
  lines.push("## Audit Checks");
  lines.push("| ID | Period | Check | Expected | Actual | Cells | Status | Detail |");
  lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    const cellsStr = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period ?? "—")} | ${mdCell(c.title)} | ${mdCell(c.formattedExpected ?? "—")} | ${mdCell(c.formattedActual ?? "—")} | ${mdCell(cellsStr)} | **${c.status}** | ${mdCell(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("");
    lines.push("## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  lines.push("");
  lines.push(
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 946 / IFRS 10 fund NAV, carried interest & ILPA multiples verifier)._`,
  );
  return lines.join("\n");
}
