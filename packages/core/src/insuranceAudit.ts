/**
 * Crossfoot v6.0.0 — Institutional ASC 944 / IFRS 17 Insurance & Reinsurance Accounting,
 * Loss-Reserve & IBNR Rollforward, Underwriting Combined Ratio, Reinsurance Recoverables,
 * Deferred Acquisition Costs (DAC) & IFRS 17 Contractual Service Margin (CSM) Audit Engine!
 *
 * Deterministic zero-upload verification of P&C, Life, Reinsurance & InsurTech statutory / GAAP / IFRS filings:
 *  1. Gross-to-Net Written & Earned Premiums Proof (`ASC 944-605` / `IFRS 17`):
 *     - Gross Written Premiums − Ceded Written Premiums === Net Written Premiums
 *     - Net Written Premiums − Change in Net Unearned Premium Reserve (or + Beg UPR − End UPR) === Net Earned Premiums
 *  2. Loss & LAE Reserve Rollforward (`ASC 944-40-50-3` / `IFRS 17` LIC):
 *     - Beg Gross Loss Reserves − Beg Reinsurance Recoverables === Beg Net Loss Reserves
 *     - Beg Net Loss Reserves + Net Incurred Losses (Current Year + Prior-Year Development) − Net Paid Losses + FX / Acq / Other === End Net Loss Reserves
 *     - End Gross Loss Reserves − End Reinsurance Recoverables === End Net Loss Reserves
 *     - Case Reserves + IBNR Reserves === Gross (or Net) Loss Reserves (when reported)
 *     - Chronological Consecutive-Period Opening Carryforward proof
 *  3. Underwriting Profitability & Combined Ratio Proof (`ASC 944` / Statutory / AM Best):
 *     - Loss Ratio === Net Incurred Losses & LAE / Net Earned Premiums
 *     - Expense Ratio === Underwriting & Acquisition Expenses / Net Earned Premiums
 *     - Combined Ratio === Loss Ratio + Expense Ratio
 *     - Underwriting Income / (Loss) === Net Earned Premiums − Net Incurred Losses & LAE − Underwriting Expenses
 *  4. IFRS 17 Contractual Service Margin (CSM) Rollforward Proof (`IFRS 17.44` / `17.101`):
 *     - Beg CSM + New Business CSM + Interest Accretion + Estimate Changes / Unlocking − CSM Release to P&L + FX / Other === End CSM
 *     - Chronological Consecutive-Period Opening Carryforward proof
 *  5. Deferred Acquisition Costs (DAC) Rollforward Proof (`ASC 944-30` / `ASU 2018-12` LDTI):
 *     - Beg DAC + Costs Deferred − DAC Amortization − DAC Write-Offs + FX / Other === End DAC
 *  6. Institutional Actuarial & Credit-Rating Risk Watches (AMBER — all independent!):
 *     - Unprofitable Underwriting Watch: `Combined Ratio > 100%`
 *     - Adverse Prior-Year Loss Reserve Development Watch: `Prior-Year Development / Beg Net Reserves > 2%`
 *     - Reinsurance Counterparty Concentration Watch: `End Reinsurance Recoverables / End Gross Reserves > 35%`
 *     - High IBNR Actuarial Estimation Uncertainty Watch: `IBNR / Total Reserves > 65%`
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

export interface InsuranceCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type InsuranceCheckKind =
  | "INS_PREMIUM_PROOF"
  | "INS_RESERVE_ROLLFORWARD_PROOF"
  | "INS_COMBINED_RATIO_PROOF"
  | "INS_IFRS17_CSM_PROOF"
  | "INS_DAC_ROLLFORWARD_PROOF"
  | "INS_ACTUARIAL_RISK_WATCH"
  | "INS_EVAL_ERROR";

export interface InsuranceAuditCheck {
  id: string;
  kind: InsuranceCheckKind;
  accountKey?: string;
  sheet: string;
  period?: string;
  title: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: InsuranceCellRef[];
}

export interface InsurancePeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // Premiums
  grossWrittenPremiums?: number;
  cededWrittenPremiums?: number;
  netWrittenPremiums?: number;
  changeInNetUpr?: number;
  netEarnedPremiums?: number;
  // Underwriting & Ratios
  netIncurredLosses?: number;
  currentYearLosses?: number;
  priorYearDevelopment?: number;
  underwritingExpenses?: number;
  underwritingIncome?: number;
  reportedLossRatio?: number;
  reportedExpenseRatio?: number;
  reportedCombinedRatio?: number;
  // Loss & LAE Reserves Rollforward
  begGrossReserves?: number;
  begReinsRecoverables?: number;
  begNetReserves?: number;
  netPaidLosses?: number;
  reservesFxOther?: number;
  endGrossReserves?: number;
  endReinsRecoverables?: number;
  endNetReserves?: number;
  caseReserves?: number;
  ibnrReserves?: number;
  // IFRS 17 CSM Rollforward
  begCsm?: number;
  newBusinessCsm?: number;
  csmInterestAccretion?: number;
  csmEstimateChanges?: number;
  csmReleasePnl?: number;
  csmFxOther?: number;
  endCsm?: number;
  // DAC Rollforward
  begDac?: number;
  dacDeferred?: number;
  dacAmortization?: number;
  dacWriteOffs?: number;
  dacFxOther?: number;
  endDac?: number;
  refs: InsuranceCellRef[];
}

export interface InsuranceMetrics {
  standardLabel: string;
  periodCount: number;
  hasPremiumSchedule: boolean;
  hasReserveRollforward: boolean;
  hasCombinedRatio: boolean;
  hasIfrs17Csm: boolean;
  hasDacRollforward: boolean;
  latestNetEarnedPremiums?: number;
  latestPremiumCurrency?: string;
  latestCombinedRatioPct?: number;
  latestLossRatioPct?: number;
  latestExpenseRatioPct?: number;
  latestEndNetReserves?: number;
  latestReservesCurrency?: string;
  latestEndCsm?: number;
  latestCsmCurrency?: string;
}

export interface InsuranceAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: InsuranceMetrics;
  schedule: InsurancePeriodSchedule[];
  checks: InsuranceAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface InsuranceAuditOptions {
  materiality?: number;
  currency?: string;
}

type InsKey =
  | "GWP"
  | "CEDED_WP"
  | "NWP"
  | "CHG_UPR"
  | "NEP"
  | "NET_INCURRED"
  | "CUR_YR_INCURRED"
  | "PRIOR_YR_DEV"
  | "UW_EXPENSES"
  | "UW_INCOME"
  | "LOSS_RATIO"
  | "EXPENSE_RATIO"
  | "COMBINED_RATIO"
  | "BEG_GROSS_RES"
  | "BEG_REINS_REC"
  | "BEG_NET_RES"
  | "NET_PAID_LOSSES"
  | "RES_FX_OTHER"
  | "END_GROSS_RES"
  | "END_REINS_REC"
  | "END_NET_RES"
  | "CASE_RES"
  | "IBNR_RES"
  | "BEG_CSM"
  | "NEW_BIZ_CSM"
  | "CSM_INTEREST"
  | "CSM_UNLOCKING"
  | "CSM_RELEASE"
  | "CSM_FX_OTHER"
  | "END_CSM"
  | "BEG_DAC"
  | "DAC_DEFERRED"
  | "DAC_AMORT"
  | "DAC_WRITEOFF"
  | "DAC_FX_OTHER"
  | "END_DAC";

const RATIO_KEYS = new Set<InsKey>(["LOSS_RATIO", "EXPENSE_RATIO", "COMBINED_RATIO"]);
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
    case "USD":
      return "$";
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
    case "CNY":
      return "¥";
    case "KRW":
      return "₩";
    case "CHF":
      return "CHF ";
    case "HKD":
      return "HK$";
    case "SGD":
      return "S$";
    case "NZD":
      return "NZ$";
    case "MXN":
      return "MX$";
    case "BRL":
      return "R$";
    case "CAD":
      return "C$";
    case "AUD":
      return "A$";
    case "INR":
      return "₹";
    default:
      return `${code.toUpperCase()} `;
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

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function inferScaleFromText(text: string): number {
  if (
    /\b(?:in\s+)?(?:(?:[A-Z]{2,3}|euros?)\s+)?billions?\b|\(\s*(?:in\s+)?(?:[A-Z]{2,3}\s*)?[\$€£¥₹]?\s*(?:bn|[bB])\s*\)|(?:[\$€£¥₹]|\b(?:EUR|USD|GBP|CHF|CAD|AUD)\s+)bn\b/i.test(
      text,
    )
  ) {
    return 1e9;
  }
  if (
    /\b(?:in\s+)?(?:(?:[A-Z]{2,3}|euros?)\s+)?millions?\b|\(\s*(?:in\s+)?(?:[A-Z]{2,3}\s*)?[\$€£¥₹]?\s*(?:mn|mm|[mM])\s*\)|(?:[\$€£¥₹]|\b(?:EUR|USD|GBP|CHF|CAD|AUD)\s+)(?:mn|mm)\b/i.test(
      text,
    )
  ) {
    return 1e6;
  }
  if (
    /\b(?:in\s+)?(?:(?:[A-Z]{2,3}|euros?)\s+)?thousands?\b|\(\s*(?:in\s+)?(?:[A-Z]{2,3}\s*)?[\$€£¥₹]?\s*(?:000s?|[kK])\s*\)/i.test(
      text,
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
    const isParen = /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|NZD|MXN|BRL|INR|KRW|US|CA|HK|NZ|MX)?\s*[$€£¥₹₩]?\s*)?\([^)]*\)\s*%?$/i.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s) || /\(\s*[\d.,]+\s*\)\s*%$/.test(s);
    const cleaned = s.replace(/[(),$€£¥₹₩%\s,]/g, "").replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|NZD|MXN|BRL|INR|KRW|US|CA|HK|NZ|MX)/i, "");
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
  return s
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

function stripOnlyUnitParens(s: string): string {
  return s
    .replace(/\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|jpy|cny|rmb|krw|hkd|sgd|nzd|mxn|brl|inr|us\$|ca\$|\$[kmb]|000s?)\s*\)/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function isInsuranceContext(text: string): boolean {
  return /\b(?:asc\s*944|asu\s*2018-12|ldti\b|ifrs\s*17|insurance\s+(?:reserves?|underwriting|operations?|liabilities)|combined\s+ratio|loss\s+(?:and\s+lae\s+)?reserves?|ibnr\b|reinsurance\s+recoverables?|contractual\s+service\s+margin|\bcsm\b|net\s+earned\s+premiums?|gross\s+written\s+premiums?|deferred\s+acquisition\s+costs?)\b/i.test(
    text,
  );
}

function isIfrsContext(text: string): boolean {
  return /\b(?:ifrs\s*17|ifrs\b|contractual\s+service\s+margin|\bcsm\b|liability\s+for\s+incurred\s+claims)\b/i.test(text);
}

function isUsGaapContext(text: string): boolean {
  return /\b(?:asc\s*944|asu\s*2018-12|ldti\b|us\s*gaap|u\.s\.\s*gaap|statutory)\b/i.test(text);
}

function detectRowScaleMultiplier(label: string, sheetScale: number): number {
  const local = inferScaleFromText(label);
  if (local !== 1) return local;
  return sheetScale;
}

function parseInsPeriodOrder(label: string): { granularity: string; seq: number } | null {
  const pure = parsePureTemporalPeriod(label);
  if (pure) return { granularity: pure.granularity, seq: pure.seq };
  const trimmed = label.trim();
  const iso = /^((?:19|20)\d{2})-(\d{2})-(\d{2})$/.exec(trimmed);
  if (iso) return { granularity: `DATE_${Number(iso[2])}_${Number(iso[3])}`, seq: Number(iso[1]) };
  const euDot = /^(\d{1,2})\.(\d{1,2})\.((?:19|20)\d{2})$/.exec(trimmed);
  if (euDot) return { granularity: `DATE_${Number(euDot[2])}_${Number(euDot[1])}`, seq: Number(euDot[3]) };
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const euDayMon = /^(?:(?:as\s+of|as\s+at|year\s+ended|for\s+the\s+year\s+ended)\s+)?(\d{1,2})\s+(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?),?\s+((?:19|20)\d{2})$/i.exec(
    trimmed,
  );
  if (euDayMon) {
    const monKey = euDayMon[2]!.slice(0, 3).toLowerCase();
    return { granularity: `DATE_${monMap[monKey] ?? 12}_${Number(euDayMon[1])}`, seq: Number(euDayMon[3]) };
  }
  const m = /^(?:(?:as\s+of|as\s+at|year\s+ended|fiscal\s+year\s+ended|for\s+the\s+year\s+ended|twelve\s+months\s+ended)\s+)?(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    trimmed,
  );
  if (m) {
    const monKey = m[1]!.slice(0, 3).toLowerCase();
    return { granularity: `DATE_${monMap[monKey] ?? 12}_${Number(m[2])}`, seq: Number(m[3]) };
  }
  return null;
}

type ActiveInsSection = "PREM" | "RESERVE" | "CSM" | "DAC" | undefined;

const INS_BEG_RE = /\b(?:beginning|opening|start\s+of\s+(?:the\s+)?(?:period|year)|jan(?:uary)?\s*1\b|as\s+of\s+jan(?:uary)?\s*1\b)/i;
const INS_END_RE = /\b(?:ending|closing|end\s+of\s+(?:the\s+)?(?:period|year)|year[\s-]*end|dec(?:ember)?\s*31\b|as\s+of\s+dec(?:ember)?\s*31\b)/i;

function classifyInsuranceRow(
  rawLabel: string,
  activeSection?: ActiveInsSection,
  seenKeys?: Set<InsKey>,
): InsKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|revenue|total\s+revenue|ebitda|net\s+income|operating\s+income|other\s+operating\s+expenses?)\b/i.test(l)) {
    return null;
  }
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();

  // 1. Insurance Ratios (check BEFORE metric blocklist!)
  if (
    /^(?:net\s+|calendar\s+year\s+|accident\s+year\s+)?(?:(?:incurred\s+)?loss(?:\s+(?:and|&)\s+(?:lae|loss(?:\s+adjustment)?\s+expenses?))?\s+ratio|claims?\s+ratio)(?:\s*%)?$/i.test(
      lNoParen,
    )
  ) {
    return "LOSS_RATIO";
  }
  if (
    /^(?:net\s+|underwriting\s+|policy\s+)?(?:(?:acquisition\s+(?:and|&)\s+(?:other\s+|administrative\s+)?)?expense\s+ratio|underwriting\s+expense\s+ratio)(?:\s*%)?$/i.test(
      lNoParen,
    )
  ) {
    return "EXPENSE_RATIO";
  }
  if (/^(?:net\s+|total\s+|calendar\s+year\s+|undiscounted\s+)?combined\s+ratio(?:\s*%)?$/i.test(lNoParen)) {
    return "COMBINED_RATIO";
  }

  // RT50-01: Do NOT drop spelled-out "Contractual Service Margin" (contains "margin"), "Prior Years" ("years"), or "(12 months)" ("months")!
  const lForBlocklist = lNoParen.replace(/\bcontractual\s+service\s+margin\b/gi, "CSM");
  if (
    /%|\b(?:ratio|margin|pct|percent|multiple|rate|yield|bps|count|shares?|in\s+days|maturity\s+years|weighted\s+average\s+(?:days|months|years))\b/i.test(
      lForBlocklist,
    )
  ) {
    return null;
  }

  const mentionsExplicitReserves = /\b(?:loss(?:es)?|lae|claims?|reserves?|reinsurance|incurred\s+claims)\b/i.test(lNoParen);
  const mentionsExplicitPremium = /\b(?:premiums?|underwriting\s+(?:income|profit|gain|loss|expenses?))\b/i.test(lNoParen);
  const mentionsExplicitCsm = /\b(?:contractual\s+service\s+margin|\bcsm\b)\b/i.test(lNoParen);
  const mentionsExplicitDac = /\b(?:deferred\s+(?:policy\s+)?acquisition\s+costs?|\bdac\b|(?:policy\s+)?acquisition\s+costs?\s+(?:deferred|capitalized))\b/i.test(
    lNoParen,
  );

  // 2. IFRS 17 Contractual Service Margin (CSM) Rollforward (RT50-02: never hijack explicit Reserves/DAC/Premiums!)
  const isCsmRow =
    mentionsExplicitCsm ||
    (activeSection === "CSM" && !mentionsExplicitReserves && !mentionsExplicitDac && !mentionsExplicitPremium);
  if (isCsmRow) {
    if (INS_BEG_RE.test(lNoParen)) return "BEG_CSM";
    if (INS_END_RE.test(lNoParen)) return "END_CSM";
    if (/\b(?:new\s+(?:business|contracts?)|initial\s+recognition)\b/i.test(lNoParen)) return "NEW_BIZ_CSM";
    if (/\b(?:interest\s+(?:accretion|accrued))\b/i.test(lNoParen)) return "CSM_INTEREST";
    if (/\b(?:changes?\s+in\s+estimates?|estimate\s+changes?|changes?\s+that\s+relate\s+to\s+future\s+service|unlocking|experience\s+adjustments?)\b/i.test(lNoParen)) {
      return "CSM_UNLOCKING";
    }
    if (/\b(?:release|amortization|recognized\s+(?:in\s+(?:p&l|profit|earnings|insurance\s+revenue)|for\s+services?\s+provided))\b/i.test(lNoParen)) {
      return "CSM_RELEASE";
    }
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation|other\s+(?:adjustments?|changes?)|fx\s*\/?\s*other)\b/i.test(lNoParen)) {
      return "CSM_FX_OTHER";
    }
  }

  // 3. Deferred Acquisition Costs (DAC) Rollforward (ASC 944-30 / LDTI) (RT50-02: never hijack explicit Reserves/CSM/Premiums!)
  const isDacRow =
    mentionsExplicitDac ||
    (activeSection === "DAC" && !mentionsExplicitReserves && !mentionsExplicitCsm && !mentionsExplicitPremium);
  if (isDacRow) {
    if (INS_BEG_RE.test(lNoParen)) return "BEG_DAC";
    if (INS_END_RE.test(lNoParen)) return "END_DAC";
    if (/\b(?:costs?\s+deferred|acquisition\s+costs?\s+(?:capitalized|deferred)|additions?)\b/i.test(lNoParen)) return "DAC_DEFERRED";
    if (/\b(?:amortization|amortized)\b/i.test(lNoParen)) return "DAC_AMORT";
    if (/\b(?:write[\s-]*offs?|impairment|unlocking)\b/i.test(lNoParen)) return "DAC_WRITEOFF";
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation|other\s+(?:adjustments?|changes?)|fx\s*\/?\s*other)\b/i.test(lNoParen)) {
      return "DAC_FX_OTHER";
    }
  }

  // 4. Premiums & Underwriting P&L
  if (/\b(?:gross|direct(?:\s+(?:and|&)\s+assumed)?)\s+(?:premiums?\s+written|written\s+premiums?)\b/i.test(lNoParen)) return "GWP";
  if (/\b(?:ceded\s+(?:premiums?\s+written|written\s+premiums?)|reinsurance\s+premiums?\s+ceded)\b/i.test(lNoParen)) return "CEDED_WP";
  if (/\bnet\s+(?:premiums?\s+written|written\s+premiums?)\b/i.test(lNoParen)) return "NWP";
  if (/\b(?:(?:change|increase|decrease)\s+in\s+(?:net\s+)?unearned\s+premium(?:s|\s+reserves?)?)\b/i.test(lNoParen)) return "CHG_UPR";
  if (/\b(?:net\s+(?:premiums?\s+earned|earned\s+premiums?)|insurance\s+revenue)\b/i.test(lNoParen)) return "NEP";
  if (/\b(?:underwriting\s+income|underwriting\s+(?:profit|gain|loss)|net\s+underwriting\s+(?:income|result))\b/i.test(lNoParen)) return "UW_INCOME";
  if (
    /\b(?:underwriting\s+(?:(?:and|&)\s+acquisition\s+)?expenses?|policy\s+acquisition\s+(?:and|&)\s+(?:other\s+|administrative\s+)?underwriting\s+expenses?|operating\s+(?:and|&)\s+underwriting\s+expenses?)\b/i.test(
      lNoParen,
    )
  ) {
    return "UW_EXPENSES";
  }

  // 5. Loss & LAE Reserves Rollforward (ASC 944-40-50-3 / IFRS 17 LIC)
  if (/\b(?:case\s+reserves?|reported\s+case\s+reserves?)\b/i.test(lNoParen)) return "CASE_RES";
  if (/\b(?:ibnr(?:\s+reserves?)?|incurred\s+but\s+not\s+reported(?:\s+reserves?)?)\b/i.test(lNoParen)) return "IBNR_RES";
  if (/\b(?:prior[\s-]+years?\s+(?:loss\s+)?(?:reserve\s+)?development|prior\s+accident\s+years?\s+(?:development|incurred))\b/i.test(lNoParen)) {
    return "PRIOR_YR_DEV";
  }
  if (/\b(?:current[\s-]+(?:accident[\s-]+)?year\s+(?:incurred\s+)?(?:loss(?:es)?|claims?)(?:\s+(?:and|&)\s+(?:lae|loss(?:\s+adjustment)?\s+expenses?))?)\b/i.test(lNoParen)) {
    return "CUR_YR_INCURRED";
  }
  if (
    /\b(?:(?:total\s+)?(?:net\s+)?(?:(?:loss(?:es)?|claims?)\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?)\s+incurred|incurred\s+(?:loss(?:es)?|claims?)(?:\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?))?|claims?\s+incurred|net\s+incurred\s+claims?)|total\s+(?:net\s+)?incurred)\b/i.test(
      lNoParen,
    )
  ) {
    return "NET_INCURRED";
  }
  if (
    /\b(?:(?:total\s+)?(?:net\s+)?(?:(?:loss(?:es)?|claims?)\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?)\s+paid|paid\s+(?:loss(?:es)?|claims?)(?:\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?))?|claims?\s+paid)|total\s+(?:net\s+)?paid)\b/i.test(
      lNoParen,
    )
  ) {
    return "NET_PAID_LOSSES";
  }
  if (/\breinsurance\s+recoverables?\b/i.test(lNoParen)) {
    if (INS_BEG_RE.test(lNoParen)) return "BEG_REINS_REC";
    if (INS_END_RE.test(lNoParen)) return "END_REINS_REC";
    // RT50-08: Positional inference for Chubb/Travelers 10-K rollforwards ("Less: Reinsurance recoverables" at top vs bottom)!
    if (seenKeys && seenKeys.has("BEG_GROSS_RES") && !seenKeys.has("BEG_REINS_REC") && !seenKeys.has("END_GROSS_RES") && !seenKeys.has("END_NET_RES")) {
      return "BEG_REINS_REC";
    }
    return "END_REINS_REC";
  }
  if (
    /\b(?:gross\s+(?:(?:unpaid\s+)?(?:loss(?:es)?|claims?)(?:\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?))?\s+reserves?|reserves?\s+for\s+(?:unpaid\s+)?(?:loss(?:es)?|claims?)(?:\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?))?)|gross\s+liability\s+for\s+incurred\s+claims)\b/i.test(
      lNoParen,
    )
  ) {
    if (INS_BEG_RE.test(lNoParen)) return "BEG_GROSS_RES";
    if (INS_END_RE.test(lNoParen)) return "END_GROSS_RES";
    return "END_GROSS_RES";
  }
  if (
    /\b(?:net\s+(?:(?:unpaid\s+)?(?:loss(?:es)?|claims?)(?:\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?))?\s+reserves?|reserves?\s+for\s+(?:unpaid\s+)?(?:loss(?:es)?|claims?)(?:\s+(?:and|&)\s+(?:lae|(?:loss|claim)\s+(?:adjustment\s+)?expenses?))?)|(?:net\s+)?liability\s+for\s+incurred\s+claims)\b/i.test(
      lNoParen,
    )
  ) {
    if (INS_BEG_RE.test(lNoParen)) return "BEG_NET_RES";
    if (INS_END_RE.test(lNoParen)) return "END_NET_RES";
    return "END_NET_RES";
  }
  if (
    activeSection === "RESERVE" &&
    /\b(?:fx|foreign\s+(?:currency|exchange)|translation|other\s+(?:adjustments?|changes?)|fx\s*\/?\s*other)\b/i.test(lNoParen)
  ) {
    return "RES_FX_OTHER";
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: InsuranceCellRef;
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
    for (let c = 0; c < Math.min(sheet.colCount, 24); c++) {
      const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
      if (!cell) continue;
      const raw = cell.evaluatedValue ?? cell.cachedValue;
      const text = typeof raw === "string" ? raw.trim() : typeof raw === "number" && Number.isInteger(raw) && raw >= 1990 && raw <= 2099 ? String(raw) : "";
      if (!text) continue;
      if (parseInsPeriodOrder(text)) {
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

function emptyReport(sourceName: string, currency: string, warnings: string[]): InsuranceAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 944 / IFRS 17",
      periodCount: 0,
      hasPremiumSchedule: false,
      hasReserveRollforward: false,
      hasCombinedRatio: false,
      hasIfrs17Csm: false,
      hasDacRollforward: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runInsuranceAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: InsuranceAuditOptions,
): InsuranceAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: InsuranceAuditCheck[] = [];
  const schedule: InsurancePeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<InsuranceAuditCheck, "id">) => {
    checks.push({ id: `INS-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasPremiumSchedule = false;
  let hasReserveRollforward = false;
  let hasCombinedRatio = false;
  let hasIfrs17Csm = false;
  let hasDacRollforward = false;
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
    const sheetContext = isInsuranceContext(bannerText);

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

    const matchedRows: Array<{ row: number; label: string; key: InsKey }> = [];
    const distinctKeys = new Set<InsKey>();
    // RT50-02: Only initialize activeSection from bannerText if unambiguously a single schedule type!
    const bannerHasCsm = /\b(?:contractual\s+service\s+margin|\bcsm\b)\b/i.test(bannerText);
    const bannerHasDac = /\b(?:deferred\s+(?:policy\s+)?acquisition\s+costs?|\bdac\b)\b/i.test(bannerText);
    const bannerHasRes = /\b(?:loss\s+(?:(?:and|&)\s+lae\s+)?reserves?|unpaid\s+loss(?:es)?|liability\s+for\s+incurred\s+claims)\b/i.test(bannerText);
    const bannerSectionCount = (bannerHasCsm ? 1 : 0) + (bannerHasDac ? 1 : 0) + (bannerHasRes ? 1 : 0);
    let activeSection: ActiveInsSection =
      bannerSectionCount === 1
        ? bannerHasCsm
          ? "CSM"
          : bannerHasDac
            ? "DAC"
            : "RESERVE"
        : undefined;

    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      if (!lblCell) {
        activeSection = undefined;
        continue;
      }
      const lbl = String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim();
      if (!lbl) {
        activeSection = undefined;
        continue;
      }

      if (/\b(?:contractual\s+service\s+margin|\bcsm\b)\b/i.test(lbl)) {
        activeSection = "CSM";
      } else if (/\b(?:deferred\s+(?:policy\s+)?acquisition\s+costs?|\bdac\b)\b/i.test(lbl)) {
        activeSection = "DAC";
      } else if (/\b(?:(?:gross|net)\s+(?:loss(?:es)?|unpaid\s+loss(?:es)?)(?:\s+(?:and|&)\s+lae)?\s+reserves?|reserves?\s+for\s+(?:unpaid\s+)?(?:loss(?:es)?|claims?)|loss\s+(?:(?:and|&)\s+lae\s+)?reserves?\s+rollforward|unpaid\s+loss(?:es)?\s+(?:and|&)\s+lae|liability\s+for\s+incurred\s+claims)\b/i.test(lbl)) {
        activeSection = "RESERVE";
      } else if (/\b(?:premiums?\s+(?:and|&)\s+underwriting|underwriting\s+summary)\b/i.test(lbl)) {
        activeSection = "PREM";
      }

      const key = classifyInsuranceRow(lbl, activeSection, distinctKeys);
      if (key) {
        if (key === "BEG_CSM" || key === "END_CSM") activeSection = "CSM";
        else if (key === "BEG_DAC" || key === "END_DAC") activeSection = "DAC";
        else if (key === "BEG_NET_RES" || key === "END_NET_RES" || key === "BEG_GROSS_RES" || key === "END_GROSS_RES") activeSection = "RESERVE";
        else if (key === "GWP" || key === "NEP") activeSection = "PREM";
        matchedRows.push({ row: r, label: lbl, key });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("GWP") ||
      distinctKeys.has("NWP") ||
      distinctKeys.has("NEP") ||
      distinctKeys.has("COMBINED_RATIO") ||
      distinctKeys.has("BEG_GROSS_RES") ||
      distinctKeys.has("END_GROSS_RES") ||
      distinctKeys.has("BEG_NET_RES") ||
      distinctKeys.has("END_NET_RES") ||
      distinctKeys.has("BEG_CSM") ||
      distinctKeys.has("END_CSM") ||
      distinctKeys.has("BEG_DAC") ||
      distinctKeys.has("END_DAC");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetScale = inferScaleFromText(bannerText);
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetIfrs = isIfrsContext(bannerText) || distinctKeys.has("BEG_CSM") || distinctKeys.has("END_CSM");
    const sheetGaap = isUsGaapContext(bannerText);
    if (sheetIfrs && !sheetGaap) hasAnyIfrs = true;
    else if (sheetGaap) hasAnyGaap = true;
    else if (sheetIfrs) {
      hasAnyIfrs = true;
      hasAnyGaap = true;
    } else {
      hasAnyGaap = true;
    }
    const stdTag = sheetIfrs && !sheetGaap ? "IFRS 17" : "ASC 944";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * sheetScale, 1);
    // RT50-14: IEEE-754 epsilon floor so `--materiality 0` never false-fails on 0.3 - 0.1 = 0.19999999999999998 vs 0.2!
    const tolFor = (exp: number, act: number) => Math.max(moneyTol, 1e-9 * Math.max(1, sheetScale, Math.abs(exp), Math.abs(act)));
    const ratioTol = 0.0015; // 15 bps for rounding on 1-decimal percentage combined ratios (e.g. 94.2%)
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; colIdx: number; m: Map<InsKey, ExtractedCell>; errKeys: Set<InsKey> }> = [];
    for (let pcIdx = 0; pcIdx < periodCols.length; pcIdx++) {
      const pc = periodCols[pcIdx]!;
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<InsKey, ExtractedCell>();
      const errKeys = new Set<InsKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "INS_EVAL_ERROR",
            accountKey: `${mr.key}_ERR`,
            sheet: sheet.name,
            period,
            title: `Formula Error (${err}) on ${mr.label} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts affected audit checks.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }
        const rawNum = cellNumericValue(cell);
        if (rawNum === null) continue;
        // RT50-04: Respect `cell.isPercentFmt` and explicit `%` text so catastrophe ratios > 300% (3.50 = 350%) are NEVER divided by 100!
        const rawVal = cell.evaluatedValue ?? cell.cachedValue;
        const isExplicitPct = Boolean(cell.isPercentFmt) || (typeof rawVal === "string" && rawVal.includes("%"));
        let val: number;
        if (RATIO_KEYS.has(mr.key)) {
          val = !isExplicitPct && Math.abs(rawNum) > 3 ? rawNum / 100 : rawNum;
        } else {
          val = rawNum * detectRowScaleMultiplier(mr.label, sheetScale);
          // RT50-08: Positive "Decrease in unearned premiums" increases NEP -> store signed change in UPR as negative!
          if (mr.key === "CHG_UPR" && /\bdecrease\s+in\b/i.test(mr.label) && val > 0) {
            val = -val;
          }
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

    // RT50-10: Strict weak-ordering total comparator grouped by granularity so mixed-granularity columns never drop carryforwards!
    const chronoSnapshots = [...periodSnapshots].sort((a, b) => {
      const pa = parseInsPeriodOrder(a.period);
      const pb = parseInsPeriodOrder(b.period);
      const ga = pa?.granularity ?? "";
      const gb = pb?.granularity ?? "";
      if (ga !== gb) return ga < gb ? -1 : 1;
      if (pa && pb && pa.seq !== pb.seq) return pa.seq - pb.seq;
      return a.colIdx - b.colIdx;
    });
    const prevNetResByPeriod = new Map<string, { period: string; val: number; ref: InsuranceCellRef }>();
    const prevCsmByPeriod = new Map<string, { period: string; val: number; ref: InsuranceCellRef }>();
    const prevDacByPeriod = new Map<string, { period: string; val: number; ref: InsuranceCellRef }>();
    for (let i = 1; i < chronoSnapshots.length; i++) {
      const prev = chronoSnapshots[i - 1]!;
      const cur = chronoSnapshots[i]!;
      const pp = parseInsPeriodOrder(prev.period);
      const cp = parseInsPeriodOrder(cur.period);
      if (pp && cp && pp.granularity === cp.granularity && cp.seq === pp.seq + 1) {
        const pRes = prev.m.get("END_NET_RES");
        if (pRes && !prev.errKeys.has("END_NET_RES")) prevNetResByPeriod.set(cur.period, { period: prev.period, val: pRes.value, ref: pRes.ref });
        const pCsm = prev.m.get("END_CSM");
        if (pCsm && !prev.errKeys.has("END_CSM")) prevCsmByPeriod.set(cur.period, { period: prev.period, val: pCsm.value, ref: pCsm.ref });
        const pDac = prev.m.get("END_DAC");
        if (pDac && !prev.errKeys.has("END_DAC")) prevDacByPeriod.set(cur.period, { period: prev.period, val: pDac.value, ref: pDac.ref });
      }
    }

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: InsKey[]) => keys.some((k) => errKeys.has(k));

      const gwp = m.get("GWP");
      const cededWp = m.get("CEDED_WP");
      const nwp = m.get("NWP");
      const chgUpr = m.get("CHG_UPR");
      const nep = m.get("NEP");

      const netInc = m.get("NET_INCURRED");
      const curYrInc = m.get("CUR_YR_INCURRED");
      const priorYrDev = m.get("PRIOR_YR_DEV");
      const uwExp = m.get("UW_EXPENSES");
      const uwInc = m.get("UW_INCOME");
      const lossRatio = m.get("LOSS_RATIO");
      const expRatio = m.get("EXPENSE_RATIO");
      const combRatio = m.get("COMBINED_RATIO");

      const begGrossRes = m.get("BEG_GROSS_RES");
      const begReins = m.get("BEG_REINS_REC");
      const begNetRes = m.get("BEG_NET_RES");
      const netPaid = m.get("NET_PAID_LOSSES");
      const resFx = m.get("RES_FX_OTHER");
      const endGrossRes = m.get("END_GROSS_RES");
      const endReins = m.get("END_REINS_REC");
      const endNetRes = m.get("END_NET_RES");
      const caseRes = m.get("CASE_RES");
      const ibnrRes = m.get("IBNR_RES");

      const begCsm = m.get("BEG_CSM");
      const newCsm = m.get("NEW_BIZ_CSM");
      const csmInt = m.get("CSM_INTEREST");
      const csmUnlock = m.get("CSM_UNLOCKING");
      const csmRel = m.get("CSM_RELEASE");
      const csmFx = m.get("CSM_FX_OTHER");
      const endCsm = m.get("END_CSM");

      const begDac = m.get("BEG_DAC");
      const dacDef = m.get("DAC_DEFERRED");
      const dacAmort = m.get("DAC_AMORT");
      const dacWo = m.get("DAC_WRITEOFF");
      const dacFx = m.get("DAC_FX_OTHER");
      const endDac = m.get("END_DAC");

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        grossWrittenPremiums: gwp?.value,
        cededWrittenPremiums: cededWp?.value,
        netWrittenPremiums: nwp?.value,
        changeInNetUpr: chgUpr?.value,
        netEarnedPremiums: nep?.value,
        netIncurredLosses: netInc?.value,
        currentYearLosses: curYrInc?.value,
        priorYearDevelopment: priorYrDev?.value,
        underwritingExpenses: uwExp?.value,
        underwritingIncome: uwInc?.value,
        reportedLossRatio: lossRatio?.value,
        reportedExpenseRatio: expRatio?.value,
        reportedCombinedRatio: combRatio?.value,
        begGrossReserves: begGrossRes?.value,
        begReinsRecoverables: begReins?.value,
        begNetReserves: begNetRes?.value,
        netPaidLosses: netPaid?.value,
        reservesFxOther: resFx?.value,
        endGrossReserves: endGrossRes?.value,
        endReinsRecoverables: endReins?.value,
        endNetReserves: endNetRes?.value,
        caseReserves: caseRes?.value,
        ibnrReserves: ibnrRes?.value,
        begCsm: begCsm?.value,
        newBusinessCsm: newCsm?.value,
        csmInterestAccretion: csmInt?.value,
        csmEstimateChanges: csmUnlock?.value,
        csmReleasePnl: csmRel?.value,
        csmFxOther: csmFx?.value,
        endCsm: endCsm?.value,
        begDac: begDac?.value,
        dacDeferred: dacDef?.value,
        dacAmortization: dacAmort?.value,
        dacWriteOffs: dacWo?.value,
        dacFxOther: dacFx?.value,
        endDac: endDac?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // Domain-Bound Guards
      const checkNonNeg = (cell: ExtractedCell | undefined, key: InsKey, kind: InsuranceCheckKind, name: string) => {
        if (!hasErr(key) && cell && cell.value < -moneyTol) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: `>= ${zeroCcy}`,
            formattedActual: fmtCurrency(cell.value, sheetCurrency),
            detail: `${name} (${fmtCurrency(cell.value, sheetCurrency)}) cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };

      checkNonNeg(gwp, "GWP", "INS_PREMIUM_PROOF", "Gross Written Premiums");
      checkNonNeg(nwp, "NWP", "INS_PREMIUM_PROOF", "Net Written Premiums");
      checkNonNeg(nep, "NEP", "INS_PREMIUM_PROOF", "Net Earned Premiums");
      checkNonNeg(begGrossRes, "BEG_GROSS_RES", "INS_RESERVE_ROLLFORWARD_PROOF", "Beginning Gross Loss Reserves");
      checkNonNeg(begNetRes, "BEG_NET_RES", "INS_RESERVE_ROLLFORWARD_PROOF", "Beginning Net Loss Reserves");
      checkNonNeg(endGrossRes, "END_GROSS_RES", "INS_RESERVE_ROLLFORWARD_PROOF", "Ending Gross Loss Reserves");
      checkNonNeg(endNetRes, "END_NET_RES", "INS_RESERVE_ROLLFORWARD_PROOF", "Ending Net Loss Reserves");
      checkNonNeg(caseRes, "CASE_RES", "INS_RESERVE_ROLLFORWARD_PROOF", "Case Reserves");
      checkNonNeg(ibnrRes, "IBNR_RES", "INS_RESERVE_ROLLFORWARD_PROOF", "IBNR Reserves");
      checkNonNeg(begCsm, "BEG_CSM", "INS_IFRS17_CSM_PROOF", "Beginning Contractual Service Margin (CSM)");
      checkNonNeg(endCsm, "END_CSM", "INS_IFRS17_CSM_PROOF", "Ending Contractual Service Margin (CSM)");
      checkNonNeg(begDac, "BEG_DAC", "INS_DAC_ROLLFORWARD_PROOF", "Beginning Deferred Acquisition Costs (DAC)");
      checkNonNeg(endDac, "END_DAC", "INS_DAC_ROLLFORWARD_PROOF", "Ending Deferred Acquisition Costs (DAC)");

      // ── CHECK 1A: Gross-to-Net Written Premiums Proof (GWP − Ceded = NWP) ──
      if (!hasErr("GWP", "CEDED_WP", "NWP") && gwp && cededWp && nwp && gwp.value >= 0 && nwp.value >= 0) {
        hasPremiumSchedule = true;
        const cededMag = Math.abs(cededWp.value);
        const expNwp = gwp.value - cededMag;
        const ok = Math.abs(nwp.value - expNwp) <= tolFor(expNwp, nwp.value);
        pushCheck({
          kind: "INS_PREMIUM_PROOF",
          accountKey: "INS_GWP_TO_NWP_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Gross-to-Net Written Premiums Proof (${period})` : `${stdTag} Gross-to-Net Written Premiums Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNwp,
          actualValue: nwp.value,
          formattedExpected: fmtCurrency(expNwp, sheetCurrency),
          formattedActual: fmtCurrency(nwp.value, sheetCurrency),
          detail: ok
            ? `Gross Written Premiums (${fmtCurrency(gwp.value, sheetCurrency)}) − Ceded (${fmtCurrency(cededMag, sheetCurrency)}) ties to Net Written Premiums (${fmtCurrency(nwp.value, sheetCurrency)}).`
            : `Expected Net Written Premiums ${fmtCurrency(expNwp, sheetCurrency)}, but schedule reports ${fmtCurrency(nwp.value, sheetCurrency)}.`,
          refs: [gwp.ref, cededWp.ref, nwp.ref],
        });
      }

      // ── CHECK 1B: Net Written to Net Earned Premiums Proof (NWP − ΔUPR = NEP) ──
      if (!hasErr("NWP", "CHG_UPR", "NEP") && nwp && chgUpr && nep && nwp.value >= 0 && nep.value >= 0) {
        hasPremiumSchedule = true;
        // Standard statutory / GAAP: Increase in UPR reduces earned premiums (NWP - ΔUPR = NEP)
        const expNep = nwp.value - chgUpr.value;
        const ok = Math.abs(nep.value - expNep) <= tolFor(expNep, nep.value);
        pushCheck({
          kind: "INS_PREMIUM_PROOF",
          accountKey: "INS_NWP_TO_NEP_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Net Written to Net Earned Premiums Proof (${period})` : `${stdTag} Net Written to Net Earned Premiums Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNep,
          actualValue: nep.value,
          formattedExpected: fmtCurrency(expNep, sheetCurrency),
          formattedActual: fmtCurrency(nep.value, sheetCurrency),
          detail: ok
            ? `Net Written Premiums (${fmtCurrency(nwp.value, sheetCurrency)}) − Change in UPR (${fmtCurrency(chgUpr.value, sheetCurrency)}) ties to Net Earned Premiums (${fmtCurrency(nep.value, sheetCurrency)}).`
            : `Expected Net Earned Premiums ${fmtCurrency(expNep, sheetCurrency)}, but schedule reports ${fmtCurrency(nep.value, sheetCurrency)}.`,
          refs: [nwp.ref, chgUpr.ref, nep.ref],
        });
      }

      // ── CHECK 2A: Gross-to-Net Loss Reserves Tie-Outs (Beg & End) ──
      if (!hasErr("BEG_GROSS_RES", "BEG_REINS_REC", "BEG_NET_RES") && begGrossRes && begReins && begNetRes && begGrossRes.value >= 0 && begNetRes.value >= 0) {
        hasReserveRollforward = true;
        const expBegNet = begGrossRes.value - Math.abs(begReins.value);
        const ok = Math.abs(begNetRes.value - expBegNet) <= tolFor(expBegNet, begNetRes.value);
        pushCheck({
          kind: "INS_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "INS_BEG_GROSS_TO_NET_RES",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Beginning Gross-to-Net Loss Reserves Proof (${period})` : `${stdTag} Beginning Gross-to-Net Loss Reserves Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expBegNet,
          actualValue: begNetRes.value,
          formattedExpected: fmtCurrency(expBegNet, sheetCurrency),
          formattedActual: fmtCurrency(begNetRes.value, sheetCurrency),
          detail: ok
            ? `Beg Gross Reserves (${fmtCurrency(begGrossRes.value, sheetCurrency)}) − Beg Reinsurance Recoverables (${fmtCurrency(Math.abs(begReins.value), sheetCurrency)}) ties to Beg Net Reserves (${fmtCurrency(begNetRes.value, sheetCurrency)}).`
            : `Expected Beginning Net Reserves ${fmtCurrency(expBegNet, sheetCurrency)}, but schedule reports ${fmtCurrency(begNetRes.value, sheetCurrency)}.`,
          refs: [begGrossRes.ref, begReins.ref, begNetRes.ref],
        });
      }
      if (!hasErr("END_GROSS_RES", "END_REINS_REC", "END_NET_RES") && endGrossRes && endReins && endNetRes && endGrossRes.value >= 0 && endNetRes.value >= 0) {
        hasReserveRollforward = true;
        const expEndNet = endGrossRes.value - Math.abs(endReins.value);
        const ok = Math.abs(endNetRes.value - expEndNet) <= tolFor(expEndNet, endNetRes.value);
        pushCheck({
          kind: "INS_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "INS_END_GROSS_TO_NET_RES",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Ending Gross-to-Net Loss Reserves Proof (${period})` : `${stdTag} Ending Gross-to-Net Loss Reserves Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndNet,
          actualValue: endNetRes.value,
          formattedExpected: fmtCurrency(expEndNet, sheetCurrency),
          formattedActual: fmtCurrency(endNetRes.value, sheetCurrency),
          detail: ok
            ? `End Gross Reserves (${fmtCurrency(endGrossRes.value, sheetCurrency)}) − End Reinsurance Recoverables (${fmtCurrency(Math.abs(endReins.value), sheetCurrency)}) ties to End Net Reserves (${fmtCurrency(endNetRes.value, sheetCurrency)}).`
            : `Expected Ending Net Reserves ${fmtCurrency(expEndNet, sheetCurrency)}, but schedule reports ${fmtCurrency(endNetRes.value, sheetCurrency)}.`,
          refs: [endGrossRes.ref, endReins.ref, endNetRes.ref],
        });
      }

      // ── CHECK 2B: Current Year + Prior-Year Development === Net Incurred Losses ──
      if (!hasErr("CUR_YR_INCURRED", "PRIOR_YR_DEV", "NET_INCURRED") && curYrInc && priorYrDev && netInc) {
        hasReserveRollforward = true;
        const expInc = curYrInc.value + priorYrDev.value;
        const ok = Math.abs(netInc.value - expInc) <= tolFor(expInc, netInc.value);
        pushCheck({
          kind: "INS_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "INS_INCURRED_SUM_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Incurred Losses Decomposition Proof (${period})` : `${stdTag} Incurred Losses Decomposition Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expInc,
          actualValue: netInc.value,
          formattedExpected: fmtCurrency(expInc, sheetCurrency),
          formattedActual: fmtCurrency(netInc.value, sheetCurrency),
          detail: ok
            ? `Current Year Losses (${fmtCurrency(curYrInc.value, sheetCurrency)}) + Prior-Year Development (${fmtCurrency(priorYrDev.value, sheetCurrency)}) ties to Net Incurred Losses (${fmtCurrency(netInc.value, sheetCurrency)}).`
            : `Expected Net Incurred Losses ${fmtCurrency(expInc, sheetCurrency)}, but schedule reports ${fmtCurrency(netInc.value, sheetCurrency)}.`,
          refs: [curYrInc.ref, priorYrDev.ref, netInc.ref],
        });
      }

      // ── CHECK 2C: Net Loss & LAE Reserve Rollforward Proof (ASC 944-40-50-3 / IFRS 17 LIC) ──
      const totalIncurredVal = netInc ? netInc.value : curYrInc ? curYrInc.value + (priorYrDev?.value ?? 0) : undefined;
      if (
        !hasErr("BEG_NET_RES", "NET_INCURRED", "CUR_YR_INCURRED", "PRIOR_YR_DEV", "NET_PAID_LOSSES", "RES_FX_OTHER", "END_NET_RES") &&
        begNetRes &&
        endNetRes &&
        begNetRes.value >= 0 &&
        endNetRes.value >= 0 &&
        (totalIncurredVal !== undefined || netPaid || resFx)
      ) {
        hasReserveRollforward = true;
        const expEndRes = begNetRes.value + (totalIncurredVal ?? 0) - Math.abs(netPaid?.value ?? 0) + (resFx?.value ?? 0);
        const ok = Math.abs(endNetRes.value - expEndRes) <= tolFor(expEndRes, endNetRes.value);
        pushCheck({
          kind: "INS_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "INS_NET_RES_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Net Loss & LAE Reserve Rollforward Proof (${period})` : `${stdTag} Net Loss & LAE Reserve Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndRes,
          actualValue: endNetRes.value,
          formattedExpected: fmtCurrency(expEndRes, sheetCurrency),
          formattedActual: fmtCurrency(endNetRes.value, sheetCurrency),
          detail: ok
            ? `Beg Net Reserves (${fmtCurrency(begNetRes.value, sheetCurrency)}) + Incurred (${fmtCurrency(totalIncurredVal ?? 0, sheetCurrency)}) − Paid (${fmtCurrency(Math.abs(netPaid?.value ?? 0), sheetCurrency)})${resFx ? ` + FX/Other (${fmtCurrency(resFx.value, sheetCurrency)})` : ""} ties to End Net Reserves (${fmtCurrency(endNetRes.value, sheetCurrency)}).`
            : `Expected Ending Net Loss Reserves ${fmtCurrency(expEndRes, sheetCurrency)}, but schedule reports ${fmtCurrency(endNetRes.value, sheetCurrency)}.`,
          refs: [begNetRes.ref, netInc?.ref, curYrInc?.ref, priorYrDev?.ref, netPaid?.ref, resFx?.ref, endNetRes.ref].filter(
            (x): x is InsuranceCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 2D: Case + IBNR Reserve Sum Proof ──
      const reserveTarget = endGrossRes ?? endNetRes;
      let matchedCaseIbnrTarget: ExtractedCell | undefined = reserveTarget;
      if (!hasErr("CASE_RES", "IBNR_RES", "END_GROSS_RES", "END_NET_RES") && caseRes && ibnrRes && reserveTarget && caseRes.value >= 0 && ibnrRes.value >= 0) {
        hasReserveRollforward = true;
        const sumCaseIbnr = caseRes.value + ibnrRes.value;
        // Match either End Gross Reserves or End Net Reserves when both exist!
        const matchesNet = endNetRes ? Math.abs(sumCaseIbnr - endNetRes.value) <= tolFor(sumCaseIbnr, endNetRes.value) : false;
        const matchesGross = endGrossRes ? Math.abs(sumCaseIbnr - endGrossRes.value) <= tolFor(sumCaseIbnr, endGrossRes.value) : false;
        const matchedTarget = matchesGross ? endGrossRes! : matchesNet ? endNetRes! : reserveTarget;
        matchedCaseIbnrTarget = matchedTarget;
        const ok = Math.abs(sumCaseIbnr - matchedTarget.value) <= tolFor(sumCaseIbnr, matchedTarget.value);
        pushCheck({
          kind: "INS_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "INS_CASE_IBNR_SUM",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Case + IBNR Loss Reserves Sum Proof (${period})` : `${stdTag} Case + IBNR Loss Reserves Sum Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: sumCaseIbnr,
          actualValue: matchedTarget.value,
          formattedExpected: fmtCurrency(sumCaseIbnr, sheetCurrency),
          formattedActual: fmtCurrency(matchedTarget.value, sheetCurrency),
          detail: ok
            ? `Case Reserves (${fmtCurrency(caseRes.value, sheetCurrency)}) + IBNR (${fmtCurrency(ibnrRes.value, sheetCurrency)}) ties to ${matchedTarget.label} (${fmtCurrency(matchedTarget.value, sheetCurrency)}).`
            : `Case + IBNR (${fmtCurrency(sumCaseIbnr, sheetCurrency)}) does not tie to ${matchedTarget.label} (${fmtCurrency(matchedTarget.value, sheetCurrency)}).`,
          refs: [caseRes.ref, ibnrRes.ref, matchedTarget.ref],
        });
      }

      // ── CHECK 3: Underwriting Profitability & Combined Ratio Proofs ──
      // RT50-07: Guard fallback CUR_YR_INCURRED + PRIOR_YR_DEV and NEP/UW_EXPENSES errors completely & attach exact active refs!
      const incurredSourceErr = netInc ? hasErr("NET_INCURRED") : hasErr("NET_INCURRED", "CUR_YR_INCURRED", "PRIOR_YR_DEV");
      const effIncurred = !incurredSourceErr ? totalIncurredVal : undefined;
      const incurredRefs = netInc ? [netInc.ref] : [curYrInc?.ref, priorYrDev?.ref].filter((x): x is InsuranceCellRef => Boolean(x));
      const calcLossRatio =
        !hasErr("NEP") && !incurredSourceErr && nep && nep.value > moneyTol && effIncurred !== undefined
          ? effIncurred / nep.value
          : undefined;
      const calcExpRatio =
        !hasErr("NEP", "UW_EXPENSES") && nep && nep.value > moneyTol && uwExp ? Math.abs(uwExp.value) / nep.value : undefined;

      if (!hasErr("LOSS_RATIO", "NEP") && !incurredSourceErr && lossRatio && calcLossRatio !== undefined) {
        hasCombinedRatio = true;
        const ok = Math.abs(lossRatio.value - calcLossRatio) <= ratioTol;
        pushCheck({
          kind: "INS_COMBINED_RATIO_PROOF",
          accountKey: "INS_LOSS_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Underwriting Loss Ratio Proof (${period})` : `Underwriting Loss Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: calcLossRatio,
          actualValue: lossRatio.value,
          formattedExpected: fmtPct(calcLossRatio),
          formattedActual: fmtPct(lossRatio.value),
          detail: ok
            ? `Incurred Losses / Net Earned Premiums (${fmtPct(calcLossRatio)}) ties to reported Loss Ratio (${fmtPct(lossRatio.value)}).`
            : `Expected Loss Ratio ${fmtPct(calcLossRatio)}, but schedule reports ${fmtPct(lossRatio.value)}.`,
          refs: [...incurredRefs, nep?.ref, lossRatio.ref].filter((x): x is InsuranceCellRef => Boolean(x)),
        });
      }
      if (!hasErr("EXPENSE_RATIO", "NEP", "UW_EXPENSES") && expRatio && calcExpRatio !== undefined) {
        hasCombinedRatio = true;
        const ok = Math.abs(expRatio.value - calcExpRatio) <= ratioTol;
        pushCheck({
          kind: "INS_COMBINED_RATIO_PROOF",
          accountKey: "INS_EXPENSE_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Underwriting Expense Ratio Proof (${period})` : `Underwriting Expense Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: calcExpRatio,
          actualValue: expRatio.value,
          formattedExpected: fmtPct(calcExpRatio),
          formattedActual: fmtPct(expRatio.value),
          detail: ok
            ? `Underwriting Expenses / Net Earned Premiums (${fmtPct(calcExpRatio)}) ties to reported Expense Ratio (${fmtPct(expRatio.value)}).`
            : `Expected Expense Ratio ${fmtPct(calcExpRatio)}, but schedule reports ${fmtPct(expRatio.value)}.`,
          refs: [uwExp?.ref, nep?.ref, expRatio.ref].filter((x): x is InsuranceCellRef => Boolean(x)),
        });
      }
      const lrForComb = lossRatio ? lossRatio.value : calcLossRatio;
      const erForComb = expRatio ? expRatio.value : calcExpRatio;
      const combFallbackErr = (!lossRatio && (hasErr("NEP") || incurredSourceErr)) || (!expRatio && hasErr("NEP", "UW_EXPENSES"));
      if (!hasErr("COMBINED_RATIO", "LOSS_RATIO", "EXPENSE_RATIO") && !combFallbackErr && combRatio && lrForComb !== undefined && erForComb !== undefined) {
        hasCombinedRatio = true;
        const expComb = lrForComb + erForComb;
        const ok = Math.abs(combRatio.value - expComb) <= ratioTol;
        const combRefs: InsuranceCellRef[] = [
          ...(lossRatio ? [lossRatio.ref] : [...incurredRefs, ...(nep ? [nep.ref] : [])]),
          ...(expRatio ? [expRatio.ref] : [uwExp?.ref, nep?.ref].filter((x): x is InsuranceCellRef => Boolean(x))),
          combRatio.ref,
        ];
        const uniqCombRefs = combRefs.filter((r, idx, arr) => arr.findIndex((x) => x.sheet === r.sheet && x.address === r.address) === idx);
        pushCheck({
          kind: "INS_COMBINED_RATIO_PROOF",
          accountKey: "INS_COMBINED_RATIO_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Underwriting Combined Ratio Proof (${period})` : `Underwriting Combined Ratio Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expComb,
          actualValue: combRatio.value,
          formattedExpected: fmtPct(expComb),
          formattedActual: fmtPct(combRatio.value),
          detail: ok
            ? `Loss Ratio (${fmtPct(lrForComb)}) + Expense Ratio (${fmtPct(erForComb)}) ties to Combined Ratio (${fmtPct(combRatio.value)}).`
            : `Expected Combined Ratio ${fmtPct(expComb)}, but schedule reports ${fmtPct(combRatio.value)}.`,
          refs: uniqCombRefs,
        });
      }
      if (!hasErr("NEP", "UW_EXPENSES", "UW_INCOME") && !incurredSourceErr && nep && effIncurred !== undefined && uwExp && uwInc) {
        hasCombinedRatio = true;
        const expUwInc = nep.value - effIncurred - Math.abs(uwExp.value);
        const ok = Math.abs(uwInc.value - expUwInc) <= tolFor(expUwInc, uwInc.value);
        pushCheck({
          kind: "INS_COMBINED_RATIO_PROOF",
          accountKey: "INS_UW_INCOME_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Underwriting Income/(Loss) Proof (${period})` : `Underwriting Income/(Loss) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expUwInc,
          actualValue: uwInc.value,
          formattedExpected: fmtCurrency(expUwInc, sheetCurrency),
          formattedActual: fmtCurrency(uwInc.value, sheetCurrency),
          detail: ok
            ? `NEP (${fmtCurrency(nep.value, sheetCurrency)}) − Incurred Losses (${fmtCurrency(effIncurred, sheetCurrency)}) − Underwriting Expenses (${fmtCurrency(Math.abs(uwExp.value), sheetCurrency)}) ties to Underwriting Income (${fmtCurrency(uwInc.value, sheetCurrency)}).`
            : `Expected Underwriting Income/(Loss) ${fmtCurrency(expUwInc, sheetCurrency)}, but schedule reports ${fmtCurrency(uwInc.value, sheetCurrency)}.`,
          refs: [nep.ref, ...incurredRefs, uwExp.ref, uwInc.ref],
        });
      }

      // ── CHECK 4: IFRS 17 Contractual Service Margin (CSM) Rollforward Proof ──
      if (
        !hasErr("BEG_CSM", "NEW_BIZ_CSM", "CSM_INTEREST", "CSM_UNLOCKING", "CSM_RELEASE", "CSM_FX_OTHER", "END_CSM") &&
        begCsm &&
        endCsm &&
        begCsm.value >= 0 &&
        endCsm.value >= 0 &&
        (newCsm || csmInt || csmUnlock || csmRel || csmFx)
      ) {
        hasIfrs17Csm = true;
        const expEndCsm =
          begCsm.value +
          (newCsm?.value ?? 0) +
          (csmInt?.value ?? 0) +
          (csmUnlock?.value ?? 0) -
          Math.abs(csmRel?.value ?? 0) +
          (csmFx?.value ?? 0);
        const ok = Math.abs(endCsm.value - expEndCsm) <= tolFor(expEndCsm, endCsm.value);
        pushCheck({
          kind: "INS_IFRS17_CSM_PROOF",
          accountKey: "INS_CSM_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `IFRS 17 Contractual Service Margin (CSM) Rollforward Proof (${period})` : `IFRS 17 Contractual Service Margin (CSM) Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndCsm,
          actualValue: endCsm.value,
          formattedExpected: fmtCurrency(expEndCsm, sheetCurrency),
          formattedActual: fmtCurrency(endCsm.value, sheetCurrency),
          detail: ok
            ? `Beg CSM (${fmtCurrency(begCsm.value, sheetCurrency)}) + New Business (${fmtCurrency(newCsm?.value ?? 0, sheetCurrency)}) + Interest (${fmtCurrency(csmInt?.value ?? 0, sheetCurrency)})${csmUnlock ? ` + Unlocking (${fmtCurrency(csmUnlock.value, sheetCurrency)})` : ""} − Release (${fmtCurrency(Math.abs(csmRel?.value ?? 0), sheetCurrency)}) ties to End CSM (${fmtCurrency(endCsm.value, sheetCurrency)}).`
            : `Expected Ending CSM ${fmtCurrency(expEndCsm, sheetCurrency)}, but schedule reports ${fmtCurrency(endCsm.value, sheetCurrency)}.`,
          refs: [begCsm.ref, newCsm?.ref, csmInt?.ref, csmUnlock?.ref, csmRel?.ref, csmFx?.ref, endCsm.ref].filter(
            (x): x is InsuranceCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 5: ASC 944-30 Deferred Acquisition Costs (DAC) Rollforward Proof ──
      if (
        !hasErr("BEG_DAC", "DAC_DEFERRED", "DAC_AMORT", "DAC_WRITEOFF", "DAC_FX_OTHER", "END_DAC") &&
        begDac &&
        endDac &&
        begDac.value >= 0 &&
        endDac.value >= 0 &&
        (dacDef || dacAmort || dacWo || dacFx)
      ) {
        hasDacRollforward = true;
        const expEndDac = begDac.value + (dacDef?.value ?? 0) - Math.abs(dacAmort?.value ?? 0) - Math.abs(dacWo?.value ?? 0) + (dacFx?.value ?? 0);
        const ok = Math.abs(endDac.value - expEndDac) <= tolFor(expEndDac, endDac.value);
        pushCheck({
          kind: "INS_DAC_ROLLFORWARD_PROOF",
          accountKey: "INS_DAC_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 944-30 Deferred Acquisition Costs (DAC) Rollforward Proof (${period})` : `ASC 944-30 Deferred Acquisition Costs (DAC) Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndDac,
          actualValue: endDac.value,
          formattedExpected: fmtCurrency(expEndDac, sheetCurrency),
          formattedActual: fmtCurrency(endDac.value, sheetCurrency),
          detail: ok
            ? `Beg DAC (${fmtCurrency(begDac.value, sheetCurrency)}) + Deferred (${fmtCurrency(dacDef?.value ?? 0, sheetCurrency)}) − Amortization (${fmtCurrency(Math.abs(dacAmort?.value ?? 0), sheetCurrency)}) ties to End DAC (${fmtCurrency(endDac.value, sheetCurrency)}).`
            : `Expected Ending DAC ${fmtCurrency(expEndDac, sheetCurrency)}, but schedule reports ${fmtCurrency(endDac.value, sheetCurrency)}.`,
          refs: [begDac.ref, dacDef?.ref, dacAmort?.ref, dacWo?.ref, dacFx?.ref, endDac.ref].filter(
            (x): x is InsuranceCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 6: Chronological Consecutive-Period Opening Carryforwards ──
      const prevRes = prevNetResByPeriod.get(period);
      if (prevRes && begNetRes && !hasErr("BEG_NET_RES")) {
        hasReserveRollforward = true;
        const ok = Math.abs(begNetRes.value - prevRes.val) <= tolFor(prevRes.val, begNetRes.value);
        pushCheck({
          kind: "INS_RESERVE_ROLLFORWARD_PROOF",
          accountKey: "INS_NET_RES_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `Net Loss Reserves Carryforward Proof (${prevRes.period} -> ${period})` : `Net Loss Reserves Carryforward Break (${prevRes.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevRes.val,
          actualValue: begNetRes.value,
          formattedExpected: fmtCurrency(prevRes.val, sheetCurrency),
          formattedActual: fmtCurrency(begNetRes.value, sheetCurrency),
          detail: ok
            ? `Beginning Net Reserves (${fmtCurrency(begNetRes.value, sheetCurrency)}) ties to prior Ending balance (${prevRes.period}).`
            : `Beginning Net Reserves (${fmtCurrency(begNetRes.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevRes.val, sheetCurrency)}).`,
          refs: [prevRes.ref, begNetRes.ref],
        });
      }
      const prevCsm = prevCsmByPeriod.get(period);
      if (prevCsm && begCsm && !hasErr("BEG_CSM")) {
        hasIfrs17Csm = true;
        const ok = Math.abs(begCsm.value - prevCsm.val) <= tolFor(prevCsm.val, begCsm.value);
        pushCheck({
          kind: "INS_IFRS17_CSM_PROOF",
          accountKey: "INS_CSM_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `IFRS 17 CSM Carryforward Proof (${prevCsm.period} -> ${period})` : `IFRS 17 CSM Carryforward Break (${prevCsm.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevCsm.val,
          actualValue: begCsm.value,
          formattedExpected: fmtCurrency(prevCsm.val, sheetCurrency),
          formattedActual: fmtCurrency(begCsm.value, sheetCurrency),
          detail: ok
            ? `Beginning CSM (${fmtCurrency(begCsm.value, sheetCurrency)}) ties to prior Ending balance (${prevCsm.period}).`
            : `Beginning CSM (${fmtCurrency(begCsm.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevCsm.val, sheetCurrency)}).`,
          refs: [prevCsm.ref, begCsm.ref],
        });
      }
      const prevDac = prevDacByPeriod.get(period);
      if (prevDac && begDac && !hasErr("BEG_DAC")) {
        hasDacRollforward = true;
        const ok = Math.abs(begDac.value - prevDac.val) <= tolFor(prevDac.val, begDac.value);
        pushCheck({
          kind: "INS_DAC_ROLLFORWARD_PROOF",
          accountKey: "INS_DAC_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `DAC Opening Carryforward Proof (${prevDac.period} -> ${period})` : `DAC Opening Carryforward Break (${prevDac.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevDac.val,
          actualValue: begDac.value,
          formattedExpected: fmtCurrency(prevDac.val, sheetCurrency),
          formattedActual: fmtCurrency(begDac.value, sheetCurrency),
          detail: ok
            ? `Beginning DAC (${fmtCurrency(begDac.value, sheetCurrency)}) ties to prior Ending balance (${prevDac.period}).`
            : `Beginning DAC (${fmtCurrency(begDac.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevDac.val, sheetCurrency)}).`,
          refs: [prevDac.ref, begDac.ref],
        });
      }

      // ── CHECK 7: Institutional Actuarial & Rating-Agency Risk Watches (AMBER — all independent!) ──
      // 7A. Unprofitable Underwriting Watch (Combined Ratio > 100%)
      const watchCombErr = !combRatio && (hasErr("NEP", "UW_EXPENSES") || incurredSourceErr);
      const effComb = combRatio ? combRatio.value : !watchCombErr && calcLossRatio !== undefined && calcExpRatio !== undefined ? calcLossRatio + calcExpRatio : undefined;
      if (!hasErr("COMBINED_RATIO") && !watchCombErr && effComb !== undefined && effComb > 1.0 + 1e-6) {
        hasCombinedRatio = true;
        const watchRefs = combRatio
          ? [combRatio.ref, ...(nep ? [nep.ref] : [])]
          : [...incurredRefs, uwExp?.ref, nep?.ref].filter((x): x is InsuranceCellRef => Boolean(x));
        pushCheck({
          kind: "INS_ACTUARIAL_RISK_WATCH",
          accountKey: "INS_COMBINED_RATIO_OVER_100_WATCH",
          sheet: sheet.name,
          period,
          title: `Unprofitable Underwriting Watch — Combined Ratio ${fmtPct(effComb)} > 100% (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 1.0,
          actualValue: effComb,
          formattedExpected: "<= 100.00%",
          formattedActual: fmtPct(effComb),
          detail: `Combined Ratio of ${fmtPct(effComb)} exceeds 100% breakeven — core underwriting is generating an operating loss before investment income.`,
          refs: watchRefs,
        });
      }

      // 7B. Adverse Prior-Year Loss Reserve Development Watch (Prior-Year Dev > 2% of Beg Net Reserves)
      if (!hasErr("PRIOR_YR_DEV", "BEG_NET_RES") && priorYrDev && begNetRes && begNetRes.value > moneyTol && priorYrDev.value > 0.02 * begNetRes.value) {
        hasReserveRollforward = true;
        const devPct = priorYrDev.value / begNetRes.value;
        pushCheck({
          kind: "INS_ACTUARIAL_RISK_WATCH",
          accountKey: "INS_ADVERSE_PYD_WATCH",
          sheet: sheet.name,
          period,
          title: `Adverse Prior-Year Loss Reserve Development Watch (${fmtPct(devPct)}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0.02,
          actualValue: devPct,
          formattedExpected: "<= 2.00% Beg Reserves",
          formattedActual: fmtPct(devPct),
          detail: `Unfavorable prior-year reserve strengthening of ${fmtCurrency(priorYrDev.value, sheetCurrency)} (${fmtPct(devPct)} of opening reserves) signals potential historical under-reserving.`,
          refs: [priorYrDev.ref, begNetRes.ref],
        });
      }

      // 7C. Reinsurance Counterparty Concentration Watch (End Reinsurance Recoverables / End Gross Reserves > 35%)
      if (!hasErr("END_REINS_REC", "END_GROSS_RES") && endReins && endGrossRes && endGrossRes.value > moneyTol) {
        const reinsPct = Math.abs(endReins.value) / endGrossRes.value;
        if (reinsPct > 0.35) {
          hasReserveRollforward = true;
          pushCheck({
            kind: "INS_ACTUARIAL_RISK_WATCH",
            accountKey: "INS_REINSURANCE_CONCENTRATION_WATCH",
            sheet: sheet.name,
            period,
            title: `High Reinsurance Recoverables Concentration Watch (${fmtPct(reinsPct)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.35,
            actualValue: reinsPct,
            formattedExpected: "<= 35.00% Gross Reserves",
            formattedActual: fmtPct(reinsPct),
            detail: `Reinsurance Recoverables (${fmtCurrency(Math.abs(endReins.value), sheetCurrency)}) represent ${fmtPct(reinsPct)} of Gross Loss Reserves — review reinsurer AM Best credit ratings and collateral.`,
            refs: [endReins.ref, endGrossRes.ref],
          });
        }
      }

      // 7D. High IBNR Estimation Uncertainty Watch (IBNR / Total Loss Reserves > 65%)
      // RT50-12: Reuse the reserve basis matched by CHECK 2D (net vs gross) so net Case+IBNR schedules aren't diluted by gross reserves!
      const resDenom = matchedCaseIbnrTarget ?? endGrossRes ?? endNetRes;
      if (!hasErr("IBNR_RES", "END_GROSS_RES", "END_NET_RES") && ibnrRes && resDenom && resDenom.value > moneyTol) {
        const ibnrShare = ibnrRes.value / resDenom.value;
        if (ibnrShare > 0.65) {
          hasReserveRollforward = true;
          pushCheck({
            kind: "INS_ACTUARIAL_RISK_WATCH",
            accountKey: "INS_HIGH_IBNR_SHARE_WATCH",
            sheet: sheet.name,
            period,
            title: `High IBNR Actuarial Estimation Uncertainty Watch (${fmtPct(ibnrShare)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.65,
            actualValue: ibnrShare,
            formattedExpected: "<= 65.00%",
            formattedActual: fmtPct(ibnrShare),
            detail: `IBNR Reserves (${fmtCurrency(ibnrRes.value, sheetCurrency)}) represent ${fmtPct(ibnrShare)} of total reserves — elevated long-tail actuarial judgment exposure.`,
            refs: [ibnrRes.ref, resDenom.ref],
          });
        }
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across insurance sheets (${Array.from(seenCurrencies).join(", ")}) — each sheet is audited in its native currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: InsuranceAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IFRS 17"
      : hasAnyIfrs && hasAnyGaap
        ? "ASC 944 / IFRS 17"
        : "ASC 944 / LDTI";

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: InsurancePeriodSchedule) => T | undefined): { item: InsurancePeriodSchedule; val: T } | undefined => {
    const scan = (rows: InsurancePeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseInsPeriodOrder(s.period) }))
        .filter((x): x is { s: InsurancePeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseInsPeriodOrder> } => x.val !== undefined);
      if (candidates.length === 0) return undefined;
      candidates.sort((a, b) => {
        const ga = a.parsed?.granularity ?? "";
        const gb = b.parsed?.granularity ?? "";
        if (ga !== gb) return ga < gb ? -1 : 1;
        if (a.parsed && b.parsed && a.parsed.seq !== b.parsed.seq) return b.parsed.seq - a.parsed.seq;
        return b.idx - a.idx;
      });
      return { item: candidates[0]!.s, val: candidates[0]!.val };
    };
    return scan(primarySched) ?? scan(schedule);
  };

  // RT50-15: Fall back to computed ratios when underlying NEP/Incurred/Expenses exist without explicit ratio rows!
  const calcLrOf = (s: InsurancePeriodSchedule) =>
    s.reportedLossRatio !== undefined
      ? s.reportedLossRatio
      : s.netIncurredLosses !== undefined && s.netEarnedPremiums !== undefined && s.netEarnedPremiums > 0
        ? s.netIncurredLosses / s.netEarnedPremiums
        : undefined;
  const calcErOf = (s: InsurancePeriodSchedule) =>
    s.reportedExpenseRatio !== undefined
      ? s.reportedExpenseRatio
      : s.underwritingExpenses !== undefined && s.netEarnedPremiums !== undefined && s.netEarnedPremiums > 0
        ? Math.abs(s.underwritingExpenses) / s.netEarnedPremiums
        : undefined;
  const calcCombOf = (s: InsurancePeriodSchedule) => {
    if (s.reportedCombinedRatio !== undefined) return s.reportedCombinedRatio;
    const lr = calcLrOf(s);
    const er = calcErOf(s);
    return lr !== undefined && er !== undefined ? lr + er : undefined;
  };

  const latestNep = pickLatest((s) => s.netEarnedPremiums);
  const latestComb = pickLatest(calcCombOf);
  const latestLr = pickLatest(calcLrOf);
  const latestEr = pickLatest(calcErOf);
  const latestRes = pickLatest((s) => s.endNetReserves);
  const latestCsm = pickLatest((s) => s.endCsm);

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      hasPremiumSchedule,
      hasReserveRollforward,
      hasCombinedRatio,
      hasIfrs17Csm,
      hasDacRollforward,
      latestNetEarnedPremiums: latestNep?.val,
      latestPremiumCurrency: latestNep?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestCombinedRatioPct: latestComb?.val,
      latestLossRatioPct: latestLr?.val,
      latestExpenseRatioPct: latestEr?.val,
      latestEndNetReserves: latestRes?.val,
      latestReservesCurrency: latestRes?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEndCsm: latestCsm?.val,
      latestCsmCurrency: latestCsm?.item.currency ?? primaryCurrency ?? wbCurrency,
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

export function buildInsuranceAuditMemoMarkdown(
  report: InsuranceAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 944 / IFRS 17 Insurance Reserves, Combined Ratio & CSM Audit Memo");
  lines.push("");
  lines.push(`- **Client / Source:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestNetEarnedPremiums !== undefined) {
    lines.push(
      `- **Net Earned Premiums:** ${fmtCurrency(report.metrics.latestNetEarnedPremiums, report.metrics.latestPremiumCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestCombinedRatioPct !== undefined) {
    lines.push(
      `- **Combined Ratio:** ${fmtPct(report.metrics.latestCombinedRatioPct)}${report.metrics.latestLossRatioPct !== undefined && report.metrics.latestExpenseRatioPct !== undefined ? ` (Loss ${fmtPct(report.metrics.latestLossRatioPct)} + Expense ${fmtPct(report.metrics.latestExpenseRatioPct)})` : ""}`,
    );
  }
  if (report.metrics.latestEndNetReserves !== undefined) {
    lines.push(
      `- **Ending Net Loss & LAE Reserves:** ${fmtCurrency(report.metrics.latestEndNetReserves, report.metrics.latestReservesCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestEndCsm !== undefined) {
    lines.push(
      `- **Ending IFRS 17 CSM:** ${fmtCurrency(report.metrics.latestEndCsm, report.metrics.latestCsmCurrency ?? report.currency)}`,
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 944 / IFRS 17 insurance reserves, combined ratio & CSM verifier)._`,
  );
  return lines.join("\n");
}
