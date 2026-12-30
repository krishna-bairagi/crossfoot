/**
 * Crossfoot v5.8.0 — Institutional ASC 320 / ASC 321 / IFRS 9 Marketable Debt & Equity Securities
 * (HTM / AFS / Trading), SVB Underwater HTM Liquidity Risk, AOCI Unrealized Gain/Loss Rollforward
 * & ASC 326-30 Credit Impairment Audit Engine!
 *
 * Deterministic zero-upload verification of corporate treasury, bank & insurance investment portfolios:
 *  1. AFS Debt Securities Fair Value & Unrealized Gain/(Loss) Proof (`ASC 320-10-50-2` / `IFRS 9` FVOCI):
 *     - AFS Amortized Cost + Gross Unrealized Gains − Gross Unrealized Losses − AFS Allowance for Credit Losses === AFS Fair Value
 *     - AFS Net Unrealized Gain/(Loss) === Gross Unrealized Gains − Gross Unrealized Losses (when reported)
 *  2. HTM Debt Securities Carrying Value & Fair Value Proof (`ASC 320-10-50-5` / `IFRS 9` Amortized Cost):
 *     - HTM Amortized Cost − HTM Allowance for Credit Losses === HTM Net Carrying Amount
 *     - HTM Amortized Cost + HTM Gross Unrecognized Gains − HTM Gross Unrecognized Losses === HTM Fair Value
 *  3. Total Marketable Securities Classification Sum Proof (`ASC 320 / ASC 321`):
 *     - Cash Equivalents / Short-Term + AFS Fair Value + HTM Net Carrying Amount + Trading / Marketable Equity === Total Marketable Securities
 *  4. AFS AOCI Unrealized Gain/(Loss) Rollforward Proof (`ASC 220` / `ASC 320`):
 *     - Beg AOCI + Net Unrealized Holding Gain/(Loss) Arising − Reclassification Adjustment for Realized Gains/(Losses) + Tax / FX / Other === End AOCI
 *     - Chronological Consecutive-Period Opening Carryforward proof (supports reverse-chronological 10-K columns!)
 *  5. ASC 326-30 Debt Securities Credit Loss Allowance Rollforward Proof:
 *     - Beg Credit Loss Allowance + Credit Loss Provision / (Recovery) − Write-Offs + FX / Other === End Credit Loss Allowance
 *     - Chronological Consecutive-Period Opening Carryforward proof
 *  6. Institutional Treasury & Banking Risk Watches (AMBER — independent, never mutually suppressed):
 *     - SVB Underwater HTM Liquidity Watch: `(HTM Cost − HTM Fair Value) / HTM Cost > 10%`
 *     - Elevated AFS Unrealized Loss Overhang Watch: `AFS Gross Unrealized Losses / AFS Cost > 10%`
 *     - High Credit Impairment Allowance Watch: `Total ACL / Total Debt Cost > 5%`
 *     - Forced Liquidation Realized Loss Watch: `Realized Net Loss > 2%` of portfolio carrying value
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

export interface SecuritiesCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type SecuritiesCheckKind =
  | "SEC320_AFS_FV_PROOF"
  | "SEC320_HTM_PROOF"
  | "SEC320_PORTFOLIO_SUM_PROOF"
  | "SEC320_AOCI_ROLLFORWARD_PROOF"
  | "SEC320_ACL_ROLLFORWARD_PROOF"
  | "SEC320_TREASURY_RISK_WATCH"
  | "SEC320_EVAL_ERROR";

export interface SecuritiesAuditCheck {
  id: string;
  kind: SecuritiesCheckKind;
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
  refs: SecuritiesCellRef[];
}

export interface SecuritiesPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // AFS Debt
  afsAmortizedCost?: number;
  afsGrossUnrealizedGains?: number;
  afsGrossUnrealizedLosses?: number;
  afsNetUnrealizedGainLoss?: number;
  afsCreditLossAllowance?: number;
  afsFairValue?: number;
  // HTM Debt
  htmAmortizedCost?: number;
  htmCreditLossAllowance?: number;
  htmNetCarryingAmount?: number;
  htmGrossUnrecGains?: number;
  htmGrossUnrecLosses?: number;
  htmFairValue?: number;
  // Other portfolio buckets & total
  cashEquivalentsShortTerm?: number;
  tradingEquityFairValue?: number;
  totalMarketableSecurities?: number;
  // AOCI Rollforward
  begAociUnrealized?: number;
  aociHoldingGainLoss?: number;
  aociRealizedReclass?: number;
  aociTaxFxOther?: number;
  endAociUnrealized?: number;
  // ASC 326-30 Credit Loss Allowance Rollforward
  begSecAcl?: number;
  secAclProvision?: number;
  secAclWriteOffs?: number;
  secAclFxOther?: number;
  endSecAcl?: number;
  // Realized Gain/(Loss) on Sale of Securities
  realizedGainLossOnSale?: number;
  refs: SecuritiesCellRef[];
}

export interface SecuritiesMetrics {
  standardLabel: string;
  periodCount: number;
  hasAfsSchedule: boolean;
  hasHtmSchedule: boolean;
  hasAociRollforward: boolean;
  hasAclRollforward: boolean;
  latestTotalPortfolio?: number;
  latestTotalPortfolioCurrency?: string;
  latestTotalPortfolioPeriod?: string;
  latestAfsFairValue?: number;
  latestAfsCurrency?: string;
  latestHtmFairValue?: number;
  latestHtmAmortizedCost?: number;
  latestHtmCurrency?: string;
  latestHtmUnderwaterPct?: number;
  latestAfsLossOverhangPct?: number;
}

export interface SecuritiesAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: SecuritiesMetrics;
  schedule: SecuritiesPeriodSchedule[];
  checks: SecuritiesAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface SecuritiesAuditOptions {
  materiality?: number;
  currency?: string;
}

type Sec320Key =
  | "AFS_COST"
  | "AFS_GROSS_GAIN"
  | "AFS_GROSS_LOSS"
  | "AFS_NET_UNREAL"
  | "AFS_ACL"
  | "AFS_FV"
  | "HTM_COST"
  | "HTM_ACL"
  | "HTM_NET_CV"
  | "HTM_GROSS_GAIN"
  | "HTM_GROSS_LOSS"
  | "HTM_FV"
  | "CASH_EQUIV_ST"
  | "TRADING_EQUITY_FV"
  | "TOTAL_SECURITIES"
  | "TOTAL_CASH_AND_SECURITIES"
  | "BEG_AOCI"
  | "AOCI_HOLDING_GL"
  | "AOCI_RECLASS"
  | "AOCI_TAX_FX_OTHER"
  | "END_AOCI"
  | "BEG_SEC_ACL"
  | "SEC_ACL_PROVISION"
  | "SEC_ACL_WRITEOFF"
  | "SEC_ACL_FX_OTHER"
  | "END_SEC_ACL"
  | "REALIZED_GL_SALE";

const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|€)\b|€/i.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/i.test(text)) return "GBP";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\b(?:JPY|¥)\b|¥/i.test(text)) return "JPY";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bHKD\b|(?<![A-Z])HK\$/i.test(text)) return "HKD";
  if (/\bNZD\b|(?<![A-Z])NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|(?<![A-Z])MX\$/i.test(text)) return "MXN";
  if (/\bCAD\b|(?<![A-Z])CA?\$|(?<![A-Z])C\$/i.test(text)) return "CAD";
  if (/\bUSD\b|(?<![A-Z])US\$/i.test(text)) return "USD";
  if (/\bSGD\b|(?<![A-Z])S\$/i.test(text)) return "SGD";
  if (/\bBRL\b|(?<![A-Z])R\$/i.test(text)) return "BRL";
  if (/\bAUD\b|(?<![A-Z])A\$/i.test(text)) return "AUD";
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
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:[A-Z]{2,3}\s*)?[\$€£¥₹]?\s*[bB]\s*\)/i.test(text)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:[A-Z]{2,3}\s*)?[\$€£¥₹]?\s*[mM]\s*\)/i.test(text)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:[A-Z]{2,3}\s*)?[\$€£¥₹]?\s*000s?\s*\)|\(\s*\$?K\s*\)/i.test(text)) return 1e3;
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
    const isParen = /^\(.*\)$/.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s);
    const cleaned = s.replace(/[(),$€£¥₹%\s,]/g, "").replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|NZD|MXN|BRL|INR|KRW|US|CA|HK|NZ|MX)/i, "");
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

function isSecuritiesContext(text: string): boolean {
  return /\b(?:asc\s*320|asc\s*321|asc\s*326-30|ifrs\s*9\s+(?:debt|investment|marketable|financial\s+assets?)|marketable\s+(?:debt\s+)?(?:and\s+equity\s+)?securities|available[\s-]*for[\s-]*sale|held[\s-]*to[\s-]*maturity|\bafs\b|\bhtm\b|fvoci|investment\s+securities|treasury\s+securities|debt\s+securities\s+portfolio)\b/i.test(
    text,
  );
}

function isIfrsContext(text: string): boolean {
  return /\b(?:ifrs\s*9|ifrs\b|fvoci|fvtpl|ias\s*39)\b/i.test(text);
}

function isUsGaapContext(text: string): boolean {
  return /\b(?:asc\s*320|asc\s*321|asc\s*326|us\s*gaap|u\.s\.\s*gaap|available[\s-]*for[\s-]*sale|held[\s-]*to[\s-]*maturity)\b/i.test(text);
}

function detectRowScaleMultiplier(label: string, sheetScale: number): number {
  const local = inferScaleFromText(label);
  if (local !== 1) return local;
  return sheetScale;
}

type ActiveSecSection = "AFS" | "HTM" | "AOCI" | "ACL" | undefined;

function stripOnlyUnitParens(s: string): string {
  // RT48-07: Only strip unit/currency/footnote parentheticals — NEVER strip (AFS), (HTM), (FVOCI), (Loss), (Losses), (Gain), (Gains)!
  return s
    .replace(/\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|jpy|cny|rmb|krw|hkd|sgd|nzd|mxn|brl|inr|us\$|ca\$|\$[kmb]|000s?)\s*\)/gi, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function classifySecuritiesRow(rawLabel: string, activeSection?: ActiveSecSection): Sec320Key | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|revenue|total\s+revenue|ebitda|net\s+income|operating\s+income|accounts\s+receivable|inventory)\b/i.test(l)) {
    return null;
  }

  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();
  if (/%|\b(?:ratio|margin|pct|percent|multiple|days|months|years|yield|duration|bps|count|shares?)\b/i.test(lNoParen)) {
    return null;
  }

  // Exclude unrelated AR / Loan CECL rows if this sheet isn't purely securities
  if (/\b(?:accounts?\s+receivable|trade\s+receivable|loan\s+loss|customer\s+receivable)\b/i.test(lNoParen)) {
    return null;
  }

  // 1. Explicit Realized Gains/(Losses) on Sale of Marketable Securities (RT48-07: repeatable modifiers + available-for-sale + singular loss!)
  if (
    /\b(?:net\s+)?realized\s+(?:gains?|loss(?:es)?|gains?\s*\/\s*loss(?:es)?|loss(?:es)?\s*\/\s*gains?)\s+on\s+(?:sales?\s+of\s+)?(?:(?:marketable|available[\s-]*for[\s-]*sale|afs|htm|debt|equity|investment)\s+)*securities\b/i.test(
      lNoParen,
    ) &&
    !/\breclass/i.test(lNoParen)
  ) {
    return "REALIZED_GL_SALE";
  }

  // 2. Branch D: AOCI Unrealized Gain/(Loss) Rollforward
  const isAociRow = /\baoci\b|accumulated\s+other\s+comprehensive|unrealized\s+holding\s+(?:gain|loss)|reclassification\s+(?:adjustment\s+)?(?:for|of)\s+(?:realized\s+)?(?:gain|loss)/i.test(
    lNoParen,
  );
  if (isAociRow || activeSection === "AOCI") {
    if (/\b(?:beginning|opening|start\s+of\s+period)\b/i.test(lNoParen) && (isAociRow || activeSection === "AOCI")) {
      return "BEG_AOCI";
    }
    if (/\b(?:ending|closing|end\s+of\s+period)\b/i.test(lNoParen) && (isAociRow || activeSection === "AOCI")) {
      return "END_AOCI";
    }
    if (/\breclass(?:ification)?\b/i.test(lNoParen)) {
      return "AOCI_RECLASS";
    }
    if (/\b(?:unrealized\s+holding\s+(?:gains?|loss(?:es)?|gains?\s*\/\s*loss(?:es)?|loss(?:es)?\s*\/\s*gains?)|other\s+comprehensive\s+income\s+before\s+reclass|net\s+unrealized\s+(?:gains?|loss(?:es)?)\s+arising)\b/i.test(lNoParen)) {
      return "AOCI_HOLDING_GL";
    }
    if (activeSection === "AOCI" && /\b(?:(?:income\s+|deferred\s+)?tax\s+(?:effect|benefit|expense|provision)|fx|foreign\s+currency|translation|other)\b/i.test(lNoParen)) {
      return "AOCI_TAX_FX_OTHER";
    }
  }

  // 3. Branch E: ASC 326-30 Credit Loss Allowance Rollforward on Debt Securities
  const isAclRow = /\b(?:allowance\s+for\s+credit\s+loss(?:es)?|credit\s+loss\s+allowance|cecl\s+allowance|otti\s+allowance)\b/i.test(lNoParen);
  if (isAclRow || activeSection === "ACL") {
    if (/\b(?:beginning|opening|start\s+of\s+period)\b/i.test(lNoParen)) return "BEG_SEC_ACL";
    if (/\b(?:ending|closing|end\s+of\s+period)\b/i.test(lNoParen)) return "END_SEC_ACL";
    if (/\b(?:provision|additions?|credit\s+loss\s+(?:expense|recovery|reversal)|net\s+impairment|recoveries?)\b/i.test(lNoParen)) {
      return "SEC_ACL_PROVISION";
    }
    if (/\b(?:write[\s-]*offs?|charge[\s-]*offs?|reductions?\s+for\s+(?:sales?|write[\s-]*offs?))\b/i.test(lNoParen)) {
      return "SEC_ACL_WRITEOFF";
    }
    if (activeSection === "ACL" && /\b(?:fx|foreign\s+currency|translation|other)\b/i.test(lNoParen)) {
      return "SEC_ACL_FX_OTHER";
    }
  }

  // 4. Portfolio Totals & Other Classification Buckets (RT48-03: split Cash+Securities total vs Securities-only total!)
  if (/\btotal\s+cash(?:\s+and\s+cash)?\s+equivalents?\s+and\s+(?:marketable\s+|investment\s+)?securities\b/i.test(lNoParen)) {
    return "TOTAL_CASH_AND_SECURITIES";
  }
  if (
    /\b(?:total\s+(?:marketable\s+|investment\s+|debt\s+and\s+equity\s+)?securities|total\s+investment\s+portfolio)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:afs|available[\s-]*for[\s-]*sale|htm|held[\s-]*to[\s-]*maturity)\b/i.test(lNoParen)
  ) {
    return "TOTAL_SECURITIES";
  }
  if (/\b(?:cash\s+equivalents?|money\s+market\s+funds?|short[\s-]*term\s+deposits?)\b/i.test(lNoParen) && !/\btotal\b/i.test(lNoParen)) {
    return "CASH_EQUIV_ST";
  }
  if (
    /\b(?:trading\s+(?:debt\s+)?securities|marketable\s+equity\s+securities|equity\s+securities\s+(?:at\s+fair\s+value|fvtpl)|fvtpl\s+securities)\b/i.test(
      lNoParen,
    )
  ) {
    return "TRADING_EQUITY_FV";
  }

  // 5. Determine explicit vs section-inherited bucket (HTM vs AFS)
  const isExplicitHtm = /\b(?:htm|held[\s-]*to[\s-]*maturity)\b/i.test(lNoParen);
  const isExplicitAfs = /\b(?:afs|available[\s-]*for[\s-]*sale|fvoci)\b/i.test(lNoParen);
  const bucket: "HTM" | "AFS" | undefined = isExplicitHtm
    ? "HTM"
    : isExplicitAfs
      ? "AFS"
      : activeSection === "HTM" || activeSection === "AFS"
        ? activeSection
        : undefined;

  if (bucket === "HTM") {
    if (/\b(?:net\s+carrying\s+(?:amount|value)|carrying\s+(?:amount|value)\s+net\s+of\s+allowance|htm\s+(?:net\s+)?carrying\s+(?:amount|value))\b/i.test(lNoParen)) {
      return "HTM_NET_CV";
    }
    if (/\b(?:amortized\s+cost|gross\s+carrying\s+(?:amount|value)|adjusted\s+cost)\b/i.test(lNoParen)) {
      return "HTM_COST";
    }
    if (isAclRow || /\b(?:credit\s+loss(?:es)?\s+allowance|allowance\s+for\s+credit|cecl)\b/i.test(lNoParen)) {
      return "HTM_ACL";
    }
    if (/\b(?:gross\s+)?(?:unrecognized|unrealized)\s+gains?\b/i.test(lNoParen) && !/\bloss/i.test(lNoParen)) {
      return "HTM_GROSS_GAIN";
    }
    if (/\b(?:gross\s+)?(?:unrecognized|unrealized)\s+loss(?:es)?\b/i.test(lNoParen) && !/\bgain/i.test(lNoParen)) {
      return "HTM_GROSS_LOSS";
    }
    if (/\b(?:fair\s+value|estimated\s+fair\s+value|market\s+value)\b/i.test(lNoParen)) {
      return "HTM_FV";
    }
  }

  // AFS (or default debt security schedule when AFS is active or implied by AFS wording)
  if (bucket === "AFS" || !bucket) {
    if (/\b(?:amortized\s+cost|adjusted\s+cost)\b/i.test(lNoParen)) {
      return "AFS_COST";
    }
    if (/\b(?:net\s+unrealized\s+(?:gains?|loss(?:es)?|gains?\s*\/\s*loss(?:es)?|loss(?:es)?\s*\/\s*gains?))\b/i.test(lNoParen)) {
      return "AFS_NET_UNREAL";
    }
    if (/\b(?:gross\s+)?unrealized\s+gains?\b/i.test(lNoParen) && !/\bloss/i.test(lNoParen)) {
      return "AFS_GROSS_GAIN";
    }
    if (/\b(?:gross\s+)?unrealized\s+loss(?:es)?\b/i.test(lNoParen) && !/\bgain/i.test(lNoParen)) {
      return "AFS_GROSS_LOSS";
    }
    if (isAclRow && (bucket === "AFS" || isExplicitAfs)) {
      return "AFS_ACL";
    }
    if (
      /\b(?:fair\s+value|estimated\s+fair\s+value|market\s+value)\b/i.test(lNoParen) &&
      (bucket === "AFS" || isExplicitAfs || /\b(?:afs|available[\s-]*for[\s-]*sale|debt\s+securities|fvoci)\b/i.test(lNoParen))
    ) {
      return "AFS_FV";
    }
  }

  return null;
}

/** RT48-06: Parse both standard temporal periods (`FY 2025`, `Q1 2025`) AND SEC 10-K balance-sheet date headers (`December 31, 2025`)! */
function parseSec320PeriodOrder(label: string): { granularity: string; seq: number } | null {
  const pure = parsePureTemporalPeriod(label);
  if (pure) return { granularity: pure.granularity, seq: pure.seq };
  const m = /^(?:as\s+of\s+)?(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    label.trim(),
  );
  if (m) {
    const monKey = m[1]!.slice(0, 3).toLowerCase();
    const monMap: Record<string, number> = {
      jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
    };
    const mm = monMap[monKey] ?? 12;
    const dd = Number(m[2]);
    const yyyy = Number(m[3]);
    // Consecutive annual balance sheet dates share the same fiscal year-end month/day (e.g. Dec 31, 2024 -> Dec 31, 2025 => seq delta = 1)!
    return { granularity: `DATE_${mm}_${dd}`, seq: yyyy };
  }
  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: SecuritiesCellRef;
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
      if (parsePureTemporalPeriod(text) || /^(?:as\s+of\s+)?(?:dec(?:ember)?|mar(?:ch)?|jun(?:e)?|sep(?:tember)?)\s+\d{1,2},?\s+(?:19|20)\d{2}$/i.test(text)) {
        periods.push({ col: c, label: text });
      }
    }
    if (periods.length > bestPeriods.length) {
      bestRow = r;
      bestPeriods = periods;
      bestLabelCol = periods[0]!.col > 0 ? 0 : 1;
    }
  }
  if (bestRow < 0 || bestPeriods.length === 0) return null;
  return { headerRow: bestRow, periodCols: bestPeriods, labelCol: bestLabelCol };
}

function emptyReport(sourceName: string, currency: string, warnings: string[]): SecuritiesAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 320 / ASC 321",
      periodCount: 0,
      hasAfsSchedule: false,
      hasHtmSchedule: false,
      hasAociRollforward: false,
      hasAclRollforward: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runSecuritiesAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: SecuritiesAuditOptions,
): SecuritiesAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: SecuritiesAuditCheck[] = [];
  const schedule: SecuritiesPeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<SecuritiesAuditCheck, "id">) => {
    checks.push({ id: `SEC320-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasAfsSchedule = false;
  let hasHtmSchedule = false;
  let hasAociRollforward = false;
  let hasAclRollforward = false;
  let hasAnyIfrs = false;
  let hasAnyGaap = false;
  let primaryCurrency: string | null = opts?.currency?.toUpperCase() ?? null;
  let primarySheetName: string | null = null;
  const seenCurrencies = new Set<string>();

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    // Strict 0..headerRow banner scan (never scan data rows!)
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
    const sheetContext = isSecuritiesContext(bannerText);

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

    const matchedRows: Array<{ row: number; label: string; key: Sec320Key }> = [];
    const distinctKeys = new Set<Sec320Key>();
    let activeSection: ActiveSecSection = /\b(?:htm|held[\s-]*to[\s-]*maturity)\b/i.test(bannerText) && !/\b(?:afs|available[\s-]*for[\s-]*sale)\b/i.test(bannerText)
      ? "HTM"
      : /\b(?:afs|available[\s-]*for[\s-]*sale|fvoci)\b/i.test(bannerText)
        ? "AFS"
        : undefined;

    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      if (!lblCell) continue;
      const lbl = String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim();
      if (!lbl) continue;

      // RT48-04: Check ACL & AOCI rollforward qualifiers BEFORE switching activeSection to AFS/HTM, and clear on Total rows!
      const isRollforwardQualifier =
        /\b(?:aoci|accumulated\s+other\s+comprehensive|unrealized\s+holding|reclass(?:ification)?|beginning|opening|ending|closing|provision|write[\s-]*offs?|charge[\s-]*offs?|recoveries?|allowance\s+for\s+credit|credit\s+loss\s+allowance)\b/i.test(
          lbl,
        );
      if (/\b(?:beginning|opening)\s+(?:allowance\s+for\s+credit|credit\s+loss\s+allowance)\b/i.test(lbl)) {
        activeSection = "ACL";
      } else if (/\b(?:aoci|accumulated\s+other\s+comprehensive)\b/i.test(lbl)) {
        activeSection = "AOCI";
      } else if (
        !isRollforwardQualifier &&
        /\b(?:held[\s-]*to[\s-]*maturity|\bhtm\b)\b/i.test(lbl) &&
        !/\b(?:afs|available[\s-]*for[\s-]*sale)\b/i.test(lbl)
      ) {
        activeSection = "HTM";
      } else if (!isRollforwardQualifier && /\b(?:available[\s-]*for[\s-]*sale|\bafs\b|fvoci)\b/i.test(lbl)) {
        activeSection = "AFS";
      }

      const key = classifySecuritiesRow(lbl, activeSection);
      if (key) {
        if (key === "AFS_COST" || key === "AFS_FV") activeSection = "AFS";
        else if (key === "HTM_COST" || key === "HTM_FV" || key === "HTM_NET_CV") activeSection = "HTM";
        else if (key === "BEG_AOCI" || key === "END_AOCI") activeSection = "AOCI";
        else if (key === "BEG_SEC_ACL" || key === "END_SEC_ACL") activeSection = "ACL";
        else if (key === "TOTAL_SECURITIES" || key === "TOTAL_CASH_AND_SECURITIES") activeSection = undefined;
        matchedRows.push({ row: r, label: lbl, key });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("AFS_COST") ||
      distinctKeys.has("AFS_FV") ||
      distinctKeys.has("HTM_COST") ||
      distinctKeys.has("HTM_FV") ||
      distinctKeys.has("HTM_NET_CV") ||
      distinctKeys.has("BEG_AOCI") ||
      distinctKeys.has("BEG_SEC_ACL") ||
      distinctKeys.has("TOTAL_SECURITIES") ||
      distinctKeys.has("TOTAL_CASH_AND_SECURITIES");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;
    // If not in explicit securities context, require at least one AFS/HTM/TOTAL anchor (avoid hijacking generic AOCI/CECL sheets)
    if (!sheetContext && !distinctKeys.has("AFS_COST") && !distinctKeys.has("HTM_COST") && !distinctKeys.has("AFS_FV") && !distinctKeys.has("HTM_FV")) {
      continue;
    }

    anySheetMatched = true;
    const sheetScale = inferScaleFromText(bannerText);
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetIfrs = isIfrsContext(bannerText);
    const sheetGaap = isUsGaapContext(bannerText);
    if (sheetIfrs && !sheetGaap) hasAnyIfrs = true;
    else if (sheetGaap) hasAnyGaap = true;
    const stdTag = sheetIfrs && !sheetGaap ? "IFRS 9" : "ASC 320";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * sheetScale, 1);
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; m: Map<Sec320Key, ExtractedCell>; errKeys: Set<Sec320Key> }> = [];
    for (const pc of periodCols) {
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<Sec320Key, ExtractedCell>();
      const errKeys = new Set<Sec320Key>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "SEC320_EVAL_ERROR",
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
        const scaledVal = rawNum * detectRowScaleMultiplier(mr.label, sheetScale);
        // RT48-05: Per-row ASC 220 sign normalization for AOCI Reclassification & Tax/FX lines before summing!
        const computeAociSignedRow = (k: Sec320Key, v: number, lbl: string): number => {
          if (k === "AOCI_RECLASS") {
            const isLess = /\bless:?|deduct/i.test(lbl);
            if (isLess) return -v; // `-v` handles BOTH "Less: gains (+5) -> -5" AND "Less: losses (-5) -> +5"!
            const hasGainOnly = /\bgains?\b/i.test(lbl) && !/\bloss/i.test(lbl);
            const hasLossOnly = /\bloss(?:es)?\b/i.test(lbl) && !/\bgain/i.test(lbl);
            if (hasGainOnly && v > 0 && /\bincluded\s+in\s+net\s+income|realized\s+gains?\b/i.test(lbl)) return -v;
            if (hasLossOnly && v > 0 && /\bincluded\s+in\s+net\s+income|realized\s+loss/i.test(lbl)) return v;
            return v;
          }
          if (k === "AOCI_TAX_FX_OTHER") {
            const isTaxExpOnly = /\btax\s+(?:expense|provision)\b/i.test(lbl) && !/\bbenefit\b/i.test(lbl);
            if (isTaxExpOnly && v > 0) return -v;
            return v;
          }
          return v;
        };
        const val = computeAociSignedRow(mr.key, scaledVal, mr.label);
        const ADDITIVE_KEYS = new Set<Sec320Key>([
          "CASH_EQUIV_ST",
          "TRADING_EQUITY_FV",
          "AOCI_RECLASS",
          "AOCI_TAX_FX_OTHER",
          "SEC_ACL_PROVISION",
        ]);
        if (m.has(mr.key)) {
          // RT48-03, RT48-05, RT48-07: Sum additive sub-buckets & multi-line AOCI/ACL items instead of dropping!
          if (ADDITIVE_KEYS.has(mr.key)) {
            const prev = m.get(mr.key)!;
            m.set(mr.key, {
              value: prev.value + val,
              rawValue: prev.rawValue + rawNum,
              label: `${prev.label} + ${mr.label}`,
              ref: prev.ref,
            });
            continue;
          }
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
      periodSnapshots.push({ period, m, errKeys });
    }

    // RT48-06: Chronological lookup supporting BOTH FY/Q headers AND SEC 10-K date headers ("December 31, 2025")!
    const chronoSnapshots = [...periodSnapshots].sort((a, b) => {
      const pa = parseSec320PeriodOrder(a.period);
      const pb = parseSec320PeriodOrder(b.period);
      if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
      return 0;
    });
    const prevAociByPeriod = new Map<string, { period: string; val: number; ref: SecuritiesCellRef }>();
    const prevAclByPeriod = new Map<string, { period: string; val: number; ref: SecuritiesCellRef }>();
    for (let i = 1; i < chronoSnapshots.length; i++) {
      const prev = chronoSnapshots[i - 1]!;
      const cur = chronoSnapshots[i]!;
      const pp = parseSec320PeriodOrder(prev.period);
      const cp = parseSec320PeriodOrder(cur.period);
      if (pp && cp && pp.granularity === cp.granularity && cp.seq === pp.seq + 1) {
        const pAoci = prev.m.get("END_AOCI");
        if (pAoci && !prev.errKeys.has("END_AOCI")) {
          prevAociByPeriod.set(cur.period, { period: prev.period, val: pAoci.value, ref: pAoci.ref });
        }
        const pAcl = prev.m.get("END_SEC_ACL");
        if (pAcl && !prev.errKeys.has("END_SEC_ACL")) {
          prevAclByPeriod.set(cur.period, { period: prev.period, val: pAcl.value, ref: pAcl.ref });
        }
      }
    }

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: Sec320Key[]) => keys.some((k) => errKeys.has(k));

      const afsCost = m.get("AFS_COST");
      const afsGain = m.get("AFS_GROSS_GAIN");
      const afsLoss = m.get("AFS_GROSS_LOSS");
      const afsNetUnreal = m.get("AFS_NET_UNREAL");
      const afsAcl = m.get("AFS_ACL");
      const afsFv = m.get("AFS_FV");

      const htmCost = m.get("HTM_COST");
      const htmAcl = m.get("HTM_ACL");
      const htmNetCv = m.get("HTM_NET_CV");
      const htmGain = m.get("HTM_GROSS_GAIN");
      const htmLoss = m.get("HTM_GROSS_LOSS");
      const htmFv = m.get("HTM_FV");

      const cashEq = m.get("CASH_EQUIV_ST");
      const tradingEq = m.get("TRADING_EQUITY_FV");
      const totalSecExclCash = m.get("TOTAL_SECURITIES");
      const totalCashAndSec = m.get("TOTAL_CASH_AND_SECURITIES");
      const totalSec = totalCashAndSec ?? totalSecExclCash;

      const begAoci = m.get("BEG_AOCI");
      const aociHold = m.get("AOCI_HOLDING_GL");
      const aociReclass = m.get("AOCI_RECLASS");
      const aociTaxFx = m.get("AOCI_TAX_FX_OTHER");
      const endAoci = m.get("END_AOCI");

      const begAcl = m.get("BEG_SEC_ACL");
      const aclProv = m.get("SEC_ACL_PROVISION");
      const aclWo = m.get("SEC_ACL_WRITEOFF");
      const aclFx = m.get("SEC_ACL_FX_OTHER");
      const endAcl = m.get("END_SEC_ACL");

      const realizedGl = m.get("REALIZED_GL_SALE");

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        afsAmortizedCost: afsCost?.value,
        afsGrossUnrealizedGains: afsGain?.value,
        afsGrossUnrealizedLosses: afsLoss?.value,
        afsNetUnrealizedGainLoss: afsNetUnreal?.value,
        afsCreditLossAllowance: afsAcl?.value,
        afsFairValue: afsFv?.value,
        htmAmortizedCost: htmCost?.value,
        htmCreditLossAllowance: htmAcl?.value,
        htmNetCarryingAmount: htmNetCv?.value,
        htmGrossUnrecGains: htmGain?.value,
        htmGrossUnrecLosses: htmLoss?.value,
        htmFairValue: htmFv?.value,
        cashEquivalentsShortTerm: cashEq?.value,
        tradingEquityFairValue: tradingEq?.value,
        totalMarketableSecurities: totalSec?.value,
        begAociUnrealized: begAoci?.value,
        aociHoldingGainLoss: aociHold?.value,
        aociRealizedReclass: aociReclass?.value,
        aociTaxFxOther: aociTaxFx?.value,
        endAociUnrealized: endAoci?.value,
        begSecAcl: begAcl?.value,
        secAclProvision: aclProv?.value,
        secAclWriteOffs: aclWo?.value,
        secAclFxOther: aclFx?.value,
        endSecAcl: endAcl?.value,
        realizedGainLossOnSale: realizedGl?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // Domain-Bound Guards
      const checkNonNeg = (cell: ExtractedCell | undefined, key: Sec320Key, kind: SecuritiesCheckKind, name: string) => {
        if (!hasErr(key) && cell && cell.value < -moneyTol) {
          if (kind === "SEC320_AFS_FV_PROOF") hasAfsSchedule = true;
          else if (kind === "SEC320_HTM_PROOF") hasHtmSchedule = true;
          else if (kind === "SEC320_ACL_ROLLFORWARD_PROOF") hasAclRollforward = true;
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

      checkNonNeg(afsCost, "AFS_COST", "SEC320_AFS_FV_PROOF", "AFS Amortized Cost");
      checkNonNeg(afsGain, "AFS_GROSS_GAIN", "SEC320_AFS_FV_PROOF", "AFS Gross Unrealized Gains");
      checkNonNeg(afsFv, "AFS_FV", "SEC320_AFS_FV_PROOF", "AFS Fair Value");
      checkNonNeg(htmCost, "HTM_COST", "SEC320_HTM_PROOF", "HTM Amortized Cost");
      checkNonNeg(htmNetCv, "HTM_NET_CV", "SEC320_HTM_PROOF", "HTM Net Carrying Amount");
      checkNonNeg(htmGain, "HTM_GROSS_GAIN", "SEC320_HTM_PROOF", "HTM Gross Unrecognized Gains");
      checkNonNeg(htmFv, "HTM_FV", "SEC320_HTM_PROOF", "HTM Fair Value");
      checkNonNeg(totalSecExclCash, "TOTAL_SECURITIES", "SEC320_PORTFOLIO_SUM_PROOF", "Total Marketable Securities");
      checkNonNeg(totalCashAndSec, "TOTAL_CASH_AND_SECURITIES", "SEC320_PORTFOLIO_SUM_PROOF", "Total Cash Equivalents and Marketable Securities");
      checkNonNeg(begAcl, "BEG_SEC_ACL", "SEC320_ACL_ROLLFORWARD_PROOF", "Beginning Credit Loss Allowance");
      checkNonNeg(endAcl, "END_SEC_ACL", "SEC320_ACL_ROLLFORWARD_PROOF", "Ending Credit Loss Allowance");

      // RT48-08: Enforce ACL <= Amortized Cost domain bounds for both AFS & HTM!
      if (!hasErr("AFS_COST", "AFS_ACL") && afsCost && afsAcl && afsCost.value >= 0 && Math.abs(afsAcl.value) > afsCost.value + moneyTol) {
        hasAfsSchedule = true;
        pushCheck({
          kind: "SEC320_AFS_FV_PROOF",
          accountKey: "AFS_ACL_EXCEEDS_COST",
          sheet: sheet.name,
          period,
          title: `AFS Credit Loss Allowance Exceeds Amortized Cost (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: afsCost.value,
          actualValue: Math.abs(afsAcl.value),
          formattedExpected: `<= ${fmtCurrency(afsCost.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(Math.abs(afsAcl.value), sheetCurrency),
          detail: `AFS Credit Loss Allowance (${fmtCurrency(Math.abs(afsAcl.value), sheetCurrency)}) exceeds AFS Amortized Cost (${fmtCurrency(afsCost.value, sheetCurrency)}) — violates ASC 326-30 allowance floor.`,
          refs: [afsAcl.ref, afsCost.ref],
        });
      }
      if (!hasErr("HTM_COST", "HTM_ACL") && htmCost && htmAcl && htmCost.value >= 0 && Math.abs(htmAcl.value) > htmCost.value + moneyTol) {
        hasHtmSchedule = true;
        pushCheck({
          kind: "SEC320_HTM_PROOF",
          accountKey: "HTM_ACL_EXCEEDS_COST",
          sheet: sheet.name,
          period,
          title: `HTM Credit Loss Allowance Exceeds Amortized Cost (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: htmCost.value,
          actualValue: Math.abs(htmAcl.value),
          formattedExpected: `<= ${fmtCurrency(htmCost.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(Math.abs(htmAcl.value), sheetCurrency),
          detail: `HTM Credit Loss Allowance (${fmtCurrency(Math.abs(htmAcl.value), sheetCurrency)}) exceeds HTM Amortized Cost (${fmtCurrency(htmCost.value, sheetCurrency)}).`,
          refs: [htmAcl.ref, htmCost.ref],
        });
      }

      // ── CHECK 1A: AFS Debt Fair Value Bridge (ASC 320-10-50-2 / IFRS 9 FVOCI) ──
      if (
        !hasErr("AFS_COST", "AFS_GROSS_GAIN", "AFS_GROSS_LOSS", "AFS_NET_UNREAL", "AFS_ACL", "AFS_FV") &&
        afsCost &&
        afsFv &&
        afsCost.value >= 0 &&
        afsFv.value >= 0 &&
        (afsGain || afsLoss || afsNetUnreal || afsAcl)
      ) {
        hasAfsSchedule = true;
        const aclMag = Math.abs(afsAcl?.value ?? 0);
        const netUnrealVal =
          afsGain || afsLoss
            ? (afsGain?.value ?? 0) - Math.abs(afsLoss?.value ?? 0)
            : (afsNetUnreal?.value ?? 0);
        const expAfsFv = afsCost.value + netUnrealVal - aclMag;
        const diff = Math.abs(afsFv.value - expAfsFv);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SEC320_AFS_FV_PROOF",
          accountKey: "AFS_FV_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} AFS Debt Fair Value Bridge Proof (${period})` : `${stdTag} AFS Debt Fair Value Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAfsFv,
          actualValue: afsFv.value,
          formattedExpected: fmtCurrency(expAfsFv, sheetCurrency),
          formattedActual: fmtCurrency(afsFv.value, sheetCurrency),
          detail: ok
            ? `AFS Amortized Cost (${fmtCurrency(afsCost.value, sheetCurrency)}) + Net Unrealized (${fmtCurrency(netUnrealVal, sheetCurrency)})${afsAcl ? ` − ACL (${fmtCurrency(aclMag, sheetCurrency)})` : ""} ties to AFS Fair Value (${fmtCurrency(afsFv.value, sheetCurrency)}).`
            : `Expected AFS Fair Value ${fmtCurrency(expAfsFv, sheetCurrency)}, but schedule reports ${fmtCurrency(afsFv.value, sheetCurrency)}.`,
          refs: [afsCost.ref, afsGain?.ref, afsLoss?.ref, afsNetUnreal?.ref, afsAcl?.ref, afsFv.ref].filter(
            (x): x is SecuritiesCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 1B: AFS Gross-to-Net Unrealized Gain/(Loss) Proof ──
      if (!hasErr("AFS_GROSS_GAIN", "AFS_GROSS_LOSS", "AFS_NET_UNREAL") && afsGain && afsLoss && afsNetUnreal && afsGain.value >= 0) {
        hasAfsSchedule = true;
        const expNet = afsGain.value - Math.abs(afsLoss.value);
        const ok = Math.abs(afsNetUnreal.value - expNet) <= moneyTol;
        pushCheck({
          kind: "SEC320_AFS_FV_PROOF",
          accountKey: "AFS_NET_UNREAL_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} AFS Net Unrealized Gain/(Loss) Proof (${period})` : `${stdTag} AFS Net Unrealized Gain/(Loss) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNet,
          actualValue: afsNetUnreal.value,
          formattedExpected: fmtCurrency(expNet, sheetCurrency),
          formattedActual: fmtCurrency(afsNetUnreal.value, sheetCurrency),
          detail: ok
            ? `Gross Unrealized Gains (${fmtCurrency(afsGain.value, sheetCurrency)}) − Gross Losses (${fmtCurrency(Math.abs(afsLoss.value), sheetCurrency)}) ties to Net Unrealized (${fmtCurrency(afsNetUnreal.value, sheetCurrency)}).`
            : `Expected Net Unrealized Gain/(Loss) ${fmtCurrency(expNet, sheetCurrency)}, but schedule reports ${fmtCurrency(afsNetUnreal.value, sheetCurrency)}.`,
          refs: [afsGain.ref, afsLoss.ref, afsNetUnreal.ref],
        });
      }

      // ── CHECK 2A: HTM Net Carrying Amount Proof (Cost − ACL = Net Carrying Value) ──
      if (!hasErr("HTM_COST", "HTM_ACL", "HTM_NET_CV") && htmCost && htmAcl && htmNetCv && htmCost.value >= 0 && htmNetCv.value >= 0) {
        hasHtmSchedule = true;
        const aclMag = Math.abs(htmAcl.value);
        const expCv = htmCost.value - aclMag;
        const ok = Math.abs(htmNetCv.value - expCv) <= moneyTol;
        pushCheck({
          kind: "SEC320_HTM_PROOF",
          accountKey: "HTM_NET_CV_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} HTM Net Carrying Amount Proof (${period})` : `${stdTag} HTM Net Carrying Amount Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCv,
          actualValue: htmNetCv.value,
          formattedExpected: fmtCurrency(expCv, sheetCurrency),
          formattedActual: fmtCurrency(htmNetCv.value, sheetCurrency),
          detail: ok
            ? `HTM Amortized Cost (${fmtCurrency(htmCost.value, sheetCurrency)}) − HTM ACL (${fmtCurrency(aclMag, sheetCurrency)}) ties to Net Carrying Amount (${fmtCurrency(htmNetCv.value, sheetCurrency)}).`
            : `Expected HTM Net Carrying Amount ${fmtCurrency(expCv, sheetCurrency)}, but schedule reports ${fmtCurrency(htmNetCv.value, sheetCurrency)}.`,
          refs: [htmCost.ref, htmAcl.ref, htmNetCv.ref],
        });
      }

      // ── CHECK 2B: HTM Fair Value Bridge (Cost + Unrecognized Gains − Unrecognized Losses = HTM Fair Value) ──
      if (
        !hasErr("HTM_COST", "HTM_GROSS_GAIN", "HTM_GROSS_LOSS", "HTM_FV") &&
        htmCost &&
        htmFv &&
        htmCost.value >= 0 &&
        htmFv.value >= 0 &&
        (htmGain || htmLoss)
      ) {
        hasHtmSchedule = true;
        const expHtmFv = htmCost.value + (htmGain?.value ?? 0) - Math.abs(htmLoss?.value ?? 0);
        const htmFvDiff = Math.abs(htmFv.value - expHtmFv);
        const ok = htmFvDiff <= moneyTol;
        const htmAclHint =
          !ok && htmAcl && Math.abs(htmFvDiff - Math.abs(htmAcl.value)) <= moneyTol
            ? ` (Note: variance equals HTM ACL ${fmtCurrency(Math.abs(htmAcl.value), sheetCurrency)} — verify whether unrecognized gains/losses are disclosed relative to Net Carrying Amount rather than gross Amortized Cost.)`
            : "";
        pushCheck({
          kind: "SEC320_HTM_PROOF",
          accountKey: "HTM_FV_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} HTM Fair Value Reconciliation Proof (${period})` : `${stdTag} HTM Fair Value Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expHtmFv,
          actualValue: htmFv.value,
          formattedExpected: fmtCurrency(expHtmFv, sheetCurrency),
          formattedActual: fmtCurrency(htmFv.value, sheetCurrency),
          detail: ok
            ? `HTM Amortized Cost (${fmtCurrency(htmCost.value, sheetCurrency)}) + Unrecognized Gains (${fmtCurrency(htmGain?.value ?? 0, sheetCurrency)}) − Unrecognized Losses (${fmtCurrency(Math.abs(htmLoss?.value ?? 0), sheetCurrency)}) ties to HTM Fair Value (${fmtCurrency(htmFv.value, sheetCurrency)}).`
            : `Expected HTM Fair Value ${fmtCurrency(expHtmFv, sheetCurrency)}, but schedule reports ${fmtCurrency(htmFv.value, sheetCurrency)}.${htmAclHint}`,
          refs: [htmCost.ref, htmGain?.ref, htmLoss?.ref, htmFv.ref].filter((x): x is SecuritiesCellRef => Boolean(x)),
        });
      }

      // ── CHECK 3: Total Marketable Securities Classification Sum Proof (RT48-03: separate Securities-Only vs Cash+Securities & deduct HTM ACL on gross fallback!) ──
      const htmCarryingVal = htmNetCv ? htmNetCv.value : htmCost ? htmCost.value - Math.abs(htmAcl?.value ?? 0) : undefined;
      const htmCarryingRefs = htmNetCv ? [htmNetCv.ref] : htmCost ? [htmCost.ref, ...(htmAcl ? [htmAcl.ref] : [])] : [];
      const secOnlyParts: Array<{ val: number; refs: SecuritiesCellRef[] }> = [];
      if (afsFv) secOnlyParts.push({ val: afsFv.value, refs: [afsFv.ref] });
      if (htmCarryingVal !== undefined) secOnlyParts.push({ val: htmCarryingVal, refs: htmCarryingRefs });
      if (tradingEq) secOnlyParts.push({ val: tradingEq.value, refs: [tradingEq.ref] });

      if (
        !hasErr("CASH_EQUIV_ST", "AFS_FV", "HTM_NET_CV", "HTM_COST", "HTM_ACL", "TRADING_EQUITY_FV", "TOTAL_CASH_AND_SECURITIES") &&
        totalCashAndSec &&
        totalCashAndSec.value >= 0
      ) {
        const allParts = cashEq ? [{ val: cashEq.value, refs: [cashEq.ref] }, ...secOnlyParts] : secOnlyParts;
        if (allParts.length >= 2) {
          const expTotal = allParts.reduce((acc, p) => acc + p.val, 0);
          const ok = Math.abs(totalCashAndSec.value - expTotal) <= moneyTol;
          pushCheck({
            kind: "SEC320_PORTFOLIO_SUM_PROOF",
            accountKey: "PORTFOLIO_TOTAL_SUM",
            sheet: sheet.name,
            period,
            title: ok
              ? `${stdTag} Cash Equivalents & Marketable Securities Sum Proof (${period})`
              : `${stdTag} Cash Equivalents & Marketable Securities Sum Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expTotal,
            actualValue: totalCashAndSec.value,
            formattedExpected: fmtCurrency(expTotal, sheetCurrency),
            formattedActual: fmtCurrency(totalCashAndSec.value, sheetCurrency),
            detail: ok
              ? `Sum of ${allParts.length} portfolio classifications (${fmtCurrency(expTotal, sheetCurrency)}) ties to Total Cash Equivalents & Marketable Securities (${fmtCurrency(totalCashAndSec.value, sheetCurrency)}).`
              : `Expected Total Cash Equivalents & Marketable Securities ${fmtCurrency(expTotal, sheetCurrency)}, but schedule reports ${fmtCurrency(totalCashAndSec.value, sheetCurrency)}.`,
            refs: [...allParts.flatMap((p) => p.refs), totalCashAndSec.ref],
          });
        }
      }
      if (
        !hasErr("CASH_EQUIV_ST", "AFS_FV", "HTM_NET_CV", "HTM_COST", "HTM_ACL", "TRADING_EQUITY_FV", "TOTAL_SECURITIES") &&
        totalSecExclCash &&
        totalSecExclCash.value >= 0
      ) {
        // When both Cash Equivalents and Total Marketable Securities appear (without Total Cash & Securities), accept exact securities-only sum (Apple/Alphabet 10-K) OR inclusive sum (corporate treasury) cleanly!
        const secOnlySum = secOnlyParts.reduce((acc, p) => acc + p.val, 0);
        const withCashSum = secOnlySum + (cashEq?.value ?? 0);
        const includeCash =
          Boolean(cashEq) &&
          !totalCashAndSec &&
          Math.abs(totalSecExclCash.value - withCashSum) <= moneyTol &&
          Math.abs(totalSecExclCash.value - secOnlySum) > moneyTol;
        const activeParts = includeCash && cashEq ? [{ val: cashEq.value, refs: [cashEq.ref] }, ...secOnlyParts] : secOnlyParts;
        if (activeParts.length >= 2) {
          const expTotal = activeParts.reduce((acc, p) => acc + p.val, 0);
          const ok = Math.abs(totalSecExclCash.value - expTotal) <= moneyTol;
          pushCheck({
            kind: "SEC320_PORTFOLIO_SUM_PROOF",
            accountKey: "PORTFOLIO_TOTAL_SUM",
            sheet: sheet.name,
            period,
            title: ok ? `${stdTag} Marketable Securities Classification Sum Proof (${period})` : `${stdTag} Marketable Securities Classification Sum Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expTotal,
            actualValue: totalSecExclCash.value,
            formattedExpected: fmtCurrency(expTotal, sheetCurrency),
            formattedActual: fmtCurrency(totalSecExclCash.value, sheetCurrency),
            detail: ok
              ? `Sum of ${activeParts.length} portfolio classifications (${fmtCurrency(expTotal, sheetCurrency)}) ties to Total Marketable Securities (${fmtCurrency(totalSecExclCash.value, sheetCurrency)}).`
              : `Expected Total Marketable Securities ${fmtCurrency(expTotal, sheetCurrency)}, but schedule reports ${fmtCurrency(totalSecExclCash.value, sheetCurrency)}.`,
            refs: [...activeParts.flatMap((p) => p.refs), totalSecExclCash.ref],
          });
        }
      }

      // ── CHECK 4: AFS AOCI Unrealized Gain/(Loss) Rollforward Proof (ASC 220 / ASC 320) ──
      if (
        !hasErr("BEG_AOCI", "AOCI_HOLDING_GL", "AOCI_RECLASS", "AOCI_TAX_FX_OTHER", "END_AOCI") &&
        begAoci &&
        endAoci &&
        (aociHold || aociReclass || aociTaxFx)
      ) {
        hasAociRollforward = true;
        // RT48-05: Per-row ASC 220 sign normalization already applied in extraction (handles Less: gains, Less: losses, Gains included in NI, Tax Expense, and multi-row sums)!
        const expSigned = begAoci.value + (aociHold?.value ?? 0) + (aociReclass?.value ?? 0) + (aociTaxFx?.value ?? 0);
        const ok = Math.abs(endAoci.value - expSigned) <= moneyTol;
        pushCheck({
          kind: "SEC320_AOCI_ROLLFORWARD_PROOF",
          accountKey: "AOCI_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `AFS AOCI Unrealized Gain/(Loss) Rollforward Proof (${period})` : `AFS AOCI Unrealized Gain/(Loss) Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expSigned,
          actualValue: endAoci.value,
          formattedExpected: fmtCurrency(expSigned, sheetCurrency),
          formattedActual: fmtCurrency(endAoci.value, sheetCurrency),
          detail: ok
            ? `Beg AOCI (${fmtCurrency(begAoci.value, sheetCurrency)}) + Holding G/(L) (${fmtCurrency(aociHold?.value ?? 0, sheetCurrency)})${aociReclass ? ` + Reclass (${fmtCurrency(aociReclass.value, sheetCurrency)})` : ""}${aociTaxFx ? ` + Tax/Other (${fmtCurrency(aociTaxFx.value, sheetCurrency)})` : ""} ties to End AOCI (${fmtCurrency(endAoci.value, sheetCurrency)}).`
            : `Expected Ending AOCI ${fmtCurrency(expSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(endAoci.value, sheetCurrency)}.`,
          refs: [begAoci.ref, aociHold?.ref, aociReclass?.ref, aociTaxFx?.ref, endAoci.ref].filter(
            (x): x is SecuritiesCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 5: ASC 326-30 Debt Securities Credit Loss Allowance Rollforward & Cross-Tie Proof ──
      if (
        !hasErr("BEG_SEC_ACL", "SEC_ACL_PROVISION", "SEC_ACL_WRITEOFF", "SEC_ACL_FX_OTHER", "END_SEC_ACL") &&
        begAcl &&
        endAcl &&
        begAcl.value >= 0 &&
        endAcl.value >= 0 &&
        (aclProv || aclWo || aclFx)
      ) {
        hasAclRollforward = true;
        const expEndAcl = begAcl.value + (aclProv?.value ?? 0) - Math.abs(aclWo?.value ?? 0) + (aclFx?.value ?? 0);
        const ok = Math.abs(endAcl.value - expEndAcl) <= moneyTol;
        pushCheck({
          kind: "SEC320_ACL_ROLLFORWARD_PROOF",
          accountKey: "SEC_ACL_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 326-30 Securities Credit Loss Allowance Rollforward Proof (${period})` : `ASC 326-30 Securities Credit Loss Allowance Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndAcl,
          actualValue: endAcl.value,
          formattedExpected: fmtCurrency(expEndAcl, sheetCurrency),
          formattedActual: fmtCurrency(endAcl.value, sheetCurrency),
          detail: ok
            ? `Beg ACL (${fmtCurrency(begAcl.value, sheetCurrency)}) + Provision/(Recovery) (${fmtCurrency(aclProv?.value ?? 0, sheetCurrency)})${aclWo ? ` − Write-Offs (${fmtCurrency(Math.abs(aclWo.value), sheetCurrency)})` : ""} ties to End ACL (${fmtCurrency(endAcl.value, sheetCurrency)}).`
            : `Expected Ending Credit Loss Allowance ${fmtCurrency(expEndAcl, sheetCurrency)}, but schedule reports ${fmtCurrency(endAcl.value, sheetCurrency)}.`,
          refs: [begAcl.ref, aclProv?.ref, aclWo?.ref, aclFx?.ref, endAcl.ref].filter(
            (x): x is SecuritiesCellRef => Boolean(x),
          ),
        });
      }
      // RT48-08: Cross-tie AFS_ACL + HTM_ACL === END_SEC_ACL when bucket ACLs & rollforward ending balance coexist!
      if (!hasErr("AFS_ACL", "HTM_ACL", "END_SEC_ACL") && endAcl && endAcl.value >= 0 && (afsAcl || htmAcl)) {
        const bucketSum = (afsAcl ? Math.abs(afsAcl.value) : 0) + (htmAcl ? Math.abs(htmAcl.value) : 0);
        const ok = Math.abs(endAcl.value - bucketSum) <= moneyTol;
        pushCheck({
          kind: "SEC320_ACL_ROLLFORWARD_PROOF",
          accountKey: "SEC320_ACL_CROSS_TIE",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 326-30 Bucket ACL to Rollforward Ending Tie-Out (${period})` : `ASC 326-30 Bucket ACL to Rollforward Ending Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: bucketSum,
          actualValue: endAcl.value,
          formattedExpected: fmtCurrency(bucketSum, sheetCurrency),
          formattedActual: fmtCurrency(endAcl.value, sheetCurrency),
          detail: ok
            ? `Sum of portfolio Credit Loss Allowances (${fmtCurrency(bucketSum, sheetCurrency)}) ties to Ending ACL Rollforward (${fmtCurrency(endAcl.value, sheetCurrency)}).`
            : `Sum of portfolio Credit Loss Allowances (${fmtCurrency(bucketSum, sheetCurrency)}) does not tie to Ending ACL Rollforward (${fmtCurrency(endAcl.value, sheetCurrency)}).`,
          refs: [afsAcl?.ref, htmAcl?.ref, endAcl.ref].filter((x): x is SecuritiesCellRef => Boolean(x)),
        });
      }

      // ── CHECK 6: Chronological Consecutive-Period Opening Carryforward Proofs ──
      const prevAoci = prevAociByPeriod.get(period);
      if (prevAoci && begAoci && !hasErr("BEG_AOCI")) {
        hasAociRollforward = true;
        const ok = Math.abs(begAoci.value - prevAoci.val) <= moneyTol;
        pushCheck({
          kind: "SEC320_AOCI_ROLLFORWARD_PROOF",
          accountKey: "AOCI_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok
            ? `AFS AOCI Opening Carryforward Proof (${prevAoci.period} -> ${period})`
            : `AFS AOCI Opening Carryforward Break (${prevAoci.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevAoci.val,
          actualValue: begAoci.value,
          formattedExpected: fmtCurrency(prevAoci.val, sheetCurrency),
          formattedActual: fmtCurrency(begAoci.value, sheetCurrency),
          detail: ok
            ? `Beginning AOCI (${fmtCurrency(begAoci.value, sheetCurrency)}) ties to prior Ending balance (${prevAoci.period}).`
            : `Beginning AOCI (${fmtCurrency(begAoci.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevAoci.val, sheetCurrency)}).`,
          refs: [prevAoci.ref, begAoci.ref],
        });
      }
      const prevAcl = prevAclByPeriod.get(period);
      if (prevAcl && begAcl && !hasErr("BEG_SEC_ACL")) {
        hasAclRollforward = true;
        const ok = Math.abs(begAcl.value - prevAcl.val) <= moneyTol;
        pushCheck({
          kind: "SEC320_ACL_ROLLFORWARD_PROOF",
          accountKey: "SEC_ACL_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok
            ? `Credit Loss Allowance Carryforward Proof (${prevAcl.period} -> ${period})`
            : `Credit Loss Allowance Carryforward Break (${prevAcl.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevAcl.val,
          actualValue: begAcl.value,
          formattedExpected: fmtCurrency(prevAcl.val, sheetCurrency),
          formattedActual: fmtCurrency(begAcl.value, sheetCurrency),
          detail: ok
            ? `Beginning Credit Loss Allowance (${fmtCurrency(begAcl.value, sheetCurrency)}) ties to prior Ending balance (${prevAcl.period}).`
            : `Beginning Credit Loss Allowance (${fmtCurrency(begAcl.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevAcl.val, sheetCurrency)}).`,
          refs: [prevAcl.ref, begAcl.ref],
        });
      }

      // ── CHECK 7: Institutional Treasury & Banking Risk Watches (AMBER — all independent!) ──
      // 7A. SVB Deep Underwater HTM Liquidity Risk Watch ((HTM Cost − HTM Fair Value) / HTM Cost > 10%)
      if (!hasErr("HTM_COST", "HTM_FV") && htmCost && htmFv && htmCost.value > moneyTol && htmFv.value >= 0) {
        const underwaterPct = (htmCost.value - htmFv.value) / htmCost.value;
        if (underwaterPct > 0.10) {
          hasHtmSchedule = true;
          pushCheck({
            kind: "SEC320_TREASURY_RISK_WATCH",
            accountKey: "HTM_UNDERWATER_LIQUIDITY_WATCH",
            sheet: sheet.name,
            period,
            title: `Deep Underwater HTM Portfolio Watch — ${fmtPct(underwaterPct)} Unrecognized Loss (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.10,
            actualValue: underwaterPct,
            formattedExpected: "<= 10.00% MTM Loss",
            formattedActual: fmtPct(underwaterPct),
            detail: `HTM Fair Value (${fmtCurrency(htmFv.value, sheetCurrency)}) is ${fmtPct(underwaterPct)} below Amortized Cost (${fmtCurrency(htmCost.value, sheetCurrency)}) — ${fmtCurrency(htmCost.value - htmFv.value, sheetCurrency)} unrecognized loss off-BS; test liquidity / tainting risk under ASC 320-10-25.`,
            refs: [htmCost.ref, htmFv.ref],
          });
        }
      }

      // 7B. Elevated AFS Gross Unrealized Loss Overhang (>10% of AFS Amortized Cost)
      if (!hasErr("AFS_COST", "AFS_GROSS_LOSS") && afsCost && afsLoss && afsCost.value > moneyTol) {
        const lossPct = Math.abs(afsLoss.value) / afsCost.value;
        if (lossPct > 0.10) {
          hasAfsSchedule = true;
          pushCheck({
            kind: "SEC320_TREASURY_RISK_WATCH",
            accountKey: "AFS_LOSS_OVERHANG_WATCH",
            sheet: sheet.name,
            period,
            title: `Elevated AFS Unrealized Loss Overhang Watch (${fmtPct(lossPct)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.10,
            actualValue: lossPct,
            formattedExpected: "<= 10.00%",
            formattedActual: fmtPct(lossPct),
            detail: `AFS Gross Unrealized Losses (${fmtCurrency(Math.abs(afsLoss.value), sheetCurrency)}) represent ${fmtPct(lossPct)} of AFS Amortized Cost (${fmtCurrency(afsCost.value, sheetCurrency)}) — assess intent-to-sell and duration sensitivity.`,
            refs: [afsLoss.ref, afsCost.ref],
          });
        }
      }

      // 7C. Elevated Credit Impairment Allowance Watch (>5% of Debt Portfolio Cost — RT48-08 fallback to END_SEC_ACL!)
      const totalDebtCost = (afsCost && afsCost.value > 0 ? afsCost.value : 0) + (htmCost && htmCost.value > 0 ? htmCost.value : 0);
      const hasBucketAcl = Boolean(afsAcl || htmAcl);
      const totalDebtAcl = hasBucketAcl
        ? (afsAcl ? Math.abs(afsAcl.value) : 0) + (htmAcl ? Math.abs(htmAcl.value) : 0)
        : endAcl
          ? Math.abs(endAcl.value)
          : 0;
      if (!hasErr("AFS_COST", "HTM_COST", "AFS_ACL", "HTM_ACL", "END_SEC_ACL") && totalDebtCost > moneyTol && totalDebtAcl > 0) {
        const aclPct = totalDebtAcl / totalDebtCost;
        if (aclPct > 0.05) {
          pushCheck({
            kind: "SEC320_TREASURY_RISK_WATCH",
            accountKey: "SEC320_CREDIT_IMPAIRMENT_WATCH",
            sheet: sheet.name,
            period,
            title: `Elevated Debt Securities Credit Impairment Watch (${fmtPct(aclPct)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.05,
            actualValue: aclPct,
            formattedExpected: "<= 5.00%",
            formattedActual: fmtPct(aclPct),
            detail: `Total ASC 326-30 Credit Loss Allowance (${fmtCurrency(totalDebtAcl, sheetCurrency)}) represents ${fmtPct(aclPct)} of Debt Amortized Cost (${fmtCurrency(totalDebtCost, sheetCurrency)}).`,
            refs: [afsAcl?.ref, htmAcl?.ref, !hasBucketAcl ? endAcl?.ref : undefined, afsCost?.ref, htmCost?.ref].filter(
              (x): x is SecuritiesCellRef => Boolean(x),
            ),
          });
        }
      }

      // 7D. Forced Liquidation Realized Loss Watch (RT48-07: handle unsigned positive values on loss-only labels!)
      const portfolioBase =
        totalSec?.value ??
        ((afsFv?.value ?? 0) + (htmCarryingVal ?? 0) + (tradingEq?.value ?? 0) + (cashEq?.value ?? 0));
      const realizedLossOnlyLabel = realizedGl ? /\bloss(?:es)?\b/i.test(realizedGl.label) && !/\bgain/i.test(realizedGl.label) : false;
      const signedRealizedGl = realizedGl ? (realizedLossOnlyLabel && realizedGl.value > 0 ? -realizedGl.value : realizedGl.value) : undefined;
      if (!hasErr("REALIZED_GL_SALE") && realizedGl && signedRealizedGl !== undefined && signedRealizedGl < -moneyTol && portfolioBase > moneyTol) {
        const lossRatio = Math.abs(signedRealizedGl) / portfolioBase;
        if (lossRatio > 0.02) {
          pushCheck({
            kind: "SEC320_TREASURY_RISK_WATCH",
            accountKey: "SEC320_FORCED_LIQUIDATION_WATCH",
            sheet: sheet.name,
            period,
            title: `Significant Realized Loss on Securities Sales Watch (${fmtPct(lossRatio)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.02,
            actualValue: lossRatio,
            formattedExpected: "<= 2.00%",
            formattedActual: fmtPct(lossRatio),
            detail: `Realized Net Loss on Sale of Securities (${fmtCurrency(signedRealizedGl, sheetCurrency)}) equals ${fmtPct(lossRatio)} of portfolio carrying value — inspect liquidity pressure or HTM tainting implications.`,
            refs: [realizedGl.ref, totalSec?.ref].filter((x): x is SecuritiesCellRef => Boolean(x)),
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
      `Multiple currencies detected across securities sheets (${Array.from(seenCurrencies).join(", ")}) — each sheet is audited in its native currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SecuritiesAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IFRS 9 (FVOCI / Amortized Cost)"
      : hasAnyIfrs && hasAnyGaap
        ? "ASC 320 / IFRS 9"
        : "ASC 320 / ASC 321";

  // RT48-06 & RT48-12: Chronological sorting (incl. SEC 10-K date headers) + multi-sheet fallback when primary sheet lacks a metric!
  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: SecuritiesPeriodSchedule) => T | undefined): { item: SecuritiesPeriodSchedule; val: T } | undefined => {
    const scan = (rows: SecuritiesPeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseSec320PeriodOrder(s.period) }))
        .filter((x): x is { s: SecuritiesPeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseSec320PeriodOrder> } => x.val !== undefined);
      if (candidates.length === 0) return undefined;
      candidates.sort((a, b) => {
        if (a.parsed && b.parsed && a.parsed.granularity === b.parsed.granularity) return b.parsed.seq - a.parsed.seq;
        return b.idx - a.idx;
      });
      return { item: candidates[0]!.s, val: candidates[0]!.val };
    };
    return scan(primarySched) ?? scan(schedule);
  };

  const latestTot = pickLatest((s) => s.totalMarketableSecurities);
  const latestAfs = pickLatest((s) => s.afsFairValue);
  const latestHtm = pickLatest((s) =>
    s.htmAmortizedCost !== undefined && s.htmAmortizedCost > 0 && s.htmFairValue !== undefined
      ? { cost: s.htmAmortizedCost, fv: s.htmFairValue, underwaterPct: Math.max(0, (s.htmAmortizedCost - s.htmFairValue) / s.htmAmortizedCost) }
      : undefined,
  );
  const latestAfsOverhang = pickLatest((s) =>
    s.afsAmortizedCost !== undefined && s.afsAmortizedCost > 0 && s.afsGrossUnrealizedLosses !== undefined
      ? Math.abs(s.afsGrossUnrealizedLosses) / s.afsAmortizedCost
      : undefined,
  );

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      hasAfsSchedule,
      hasHtmSchedule,
      hasAociRollforward,
      hasAclRollforward,
      latestTotalPortfolio: latestTot?.val,
      latestTotalPortfolioCurrency: latestTot?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestTotalPortfolioPeriod: latestTot?.item.period,
      latestAfsFairValue: latestAfs?.val,
      latestAfsCurrency: latestAfs?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestHtmFairValue: latestHtm?.val.fv,
      latestHtmAmortizedCost: latestHtm?.val.cost,
      latestHtmCurrency: latestHtm?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestHtmUnderwaterPct: latestHtm?.val.underwaterPct,
      latestAfsLossOverhangPct: latestAfsOverhang?.val,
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

export function buildSecuritiesAuditMemoMarkdown(
  report: SecuritiesAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 320 / ASC 321 / IFRS 9 Marketable Securities (HTM / AFS / Trading) Audit Memo");
  lines.push("");
  lines.push(`- **Client / Source:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestTotalPortfolio !== undefined) {
    lines.push(
      `- **Total Marketable Securities:** ${fmtCurrency(report.metrics.latestTotalPortfolio, report.metrics.latestTotalPortfolioCurrency ?? report.currency)}${report.metrics.latestTotalPortfolioPeriod ? ` (${mdCell(report.metrics.latestTotalPortfolioPeriod)})` : ""}`,
    );
  }
  if (report.metrics.latestAfsFairValue !== undefined) {
    lines.push(
      `- **AFS Debt Fair Value:** ${fmtCurrency(report.metrics.latestAfsFairValue, report.metrics.latestAfsCurrency ?? report.currency)}${report.metrics.latestAfsLossOverhangPct !== undefined ? ` (Gross Loss Overhang ${fmtPct(report.metrics.latestAfsLossOverhangPct)})` : ""}`,
    );
  }
  if (report.metrics.latestHtmAmortizedCost !== undefined && report.metrics.latestHtmFairValue !== undefined) {
    const htmCcy = report.metrics.latestHtmCurrency ?? report.currency;
    lines.push(
      `- **HTM Debt Portfolio:** Cost ${fmtCurrency(report.metrics.latestHtmAmortizedCost, htmCcy)} vs Fair Value ${fmtCurrency(report.metrics.latestHtmFairValue, htmCcy)} (Unrecognized MTM Loss ${fmtPct(report.metrics.latestHtmUnderwaterPct ?? 0)})`,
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 320 / ASC 321 / IFRS 9 marketable securities, SVB underwater HTM & AOCI verifier)._`,
  );
  return lines.join("\n");
}
