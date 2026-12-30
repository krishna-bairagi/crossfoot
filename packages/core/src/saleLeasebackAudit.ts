/**
 * Crossfoot v5.9.0 — Institutional ASC 842-40 / IFRS 16.98-103 Sale-Leaseback Transactions,
 * Failed Sale-Leaseback Financing Obligations & ASC 845 Non-Monetary Exchanges Audit Engine!
 *
 * Deterministic zero-upload verification of REIT, PE/LBO real-estate monetization, airline & industrial sale-leasebacks:
 *  1. True Sale-Leaseback Gain/(Loss) & Off-Market Adjustment Proof:
 *     - US GAAP (`ASC 842-40-30-1`): Full Gain/(Loss) = Adjusted Proceeds (Fair Value if off-market, else Sale Price)
 *       − Carrying Amount of Asset Sold − Direct Selling Costs
 *     - IFRS (`IFRS 16.100(a)`): Partial Gain/(Loss) ONLY for rights transferred!
 *       Total Gain/(Loss) = Fair Value − Carrying Amount − Direct Selling Costs
 *       Retained Proportion = PV of Leaseback Payments (adjusted for off-market) / Fair Value
 *       Recognized Gain/(Loss) = Total Gain/(Loss) × (1 − Retained Proportion)
 *       Initial ROU Asset (IFRS 16.100(a)) = Carrying Amount × Retained Proportion
 *  2. Off-Market Sale-Leaseback Financing / Prepaid Rent Proof (`ASC 842-40-30-2` / `IFRS 16.101`):
 *     - Above-Market (`Sale Price > Fair Value`): Additional Financing Liability === Sale Price − Fair Value
 *     - Below-Market (`Sale Price < Fair Value`): Prepaid Lease Payment (ROU Adjustment) === Fair Value − Sale Price
 *  3. Failed Sale-Leaseback Financing Obligation Rollforward (`ASC 842-40-25-5` / `IFRS 16.103`):
 *     - Beg Financing Obligation + New Failed SLB Proceeds + Interest Accretion − Lease / Financing Payments + FX / Other === End Financing Obligation
 *     - Chronological Consecutive-Period Opening Carryforward proof (supports FY/Q & SEC 10-K date headers!)
 *  4. ASC 845 Non-Monetary Exchange & Cash Boot Gain/(Loss) Proof (`ASC 845-10-30`):
 *     - Fair Value of Asset Received + Cash Boot Received − Cash Boot Paid − Carrying Amount of Asset Surrendered === Gain/(Loss) on Non-Monetary Exchange
 *  5. Institutional QofE & Credit-Covenant Risk Watches (AMBER — independent, never mutually suppressed):
 *     - Off-Market Sale-Leaseback Distortion Watch: `|Sale Price − Fair Value| / Fair Value > 10%`
 *     - Failed Sale-Leaseback Debt Reclassification Watch: `End Failed SLB Financing Obligation > 0`
 *     - Non-Recurring SLB Gain Earnings-Quality Watch: `Gain on Sale-Leaseback / Operating Income > 15%`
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

export interface SlbCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type SlbCheckKind =
  | "SLB_GAIN_LOSS_PROOF"
  | "SLB_OFF_MARKET_PROOF"
  | "SLB_IFRS_ROU_PROOF"
  | "SLB_FAILED_FINANCING_PROOF"
  | "SLB_NONMONETARY_EXCHANGE_PROOF"
  | "SLB_QUALITY_WATCH"
  | "SLB_EVAL_ERROR";

export interface SlbAuditCheck {
  id: string;
  kind: SlbCheckKind;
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
  refs: SlbCellRef[];
}

export interface SlbPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // True Sale-Leaseback
  salePrice?: number;
  assetFairValue?: number;
  assetCarryingAmount?: number;
  directSellingCosts?: number;
  pvLeasebackPayments?: number;
  offMarketFinancingLiab?: number;
  offMarketPrepaidRent?: number;
  initialRouAsset?: number;
  recognizedGainLoss?: number;
  // Failed Sale-Leaseback Financing Obligation Rollforward
  begFailedSlbOblig?: number;
  newFailedSlbProceeds?: number;
  failedSlbInterest?: number;
  failedSlbPayments?: number;
  failedSlbFxOther?: number;
  endFailedSlbOblig?: number;
  // ASC 845 Non-Monetary Exchange
  nmeFvReceived?: number;
  nmeBootReceived?: number;
  nmeBootPaid?: number;
  nmeCarryingSurrendered?: number;
  nmeGainLoss?: number;
  // Auxiliary
  operatingIncome?: number;
  refs: SlbCellRef[];
}

export interface SlbMetrics {
  standardLabel: string;
  periodCount: number;
  hasTrueSlb: boolean;
  hasFailedSlb: boolean;
  hasNonMonetaryExchange: boolean;
  latestSalePrice?: number;
  latestSaleCurrency?: string;
  latestRecognizedGainLoss?: number;
  latestEndFailedSlbOblig?: number;
  latestEndFailedSlbCurrency?: string;
  latestOffMarketSpreadPct?: number;
  latestGainOpIncPct?: number;
}

export interface SlbAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: SlbMetrics;
  schedule: SlbPeriodSchedule[];
  checks: SlbAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface SlbAuditOptions {
  materiality?: number;
  currency?: string;
}

type SlbKey =
  | "SLB_SALE_PRICE"
  | "SLB_FAIR_VALUE"
  | "SLB_CARRYING_AMT"
  | "SLB_SELLING_COSTS"
  | "SLB_PV_LEASEBACK"
  | "SLB_INIT_LEASE_LIAB"
  | "SLB_OFFMKT_FINANCING"
  | "SLB_OFFMKT_PREPAID"
  | "SLB_INITIAL_ROU"
  | "SLB_GAIN_LOSS"
  | "BEG_FAILED_SLB"
  | "NEW_FAILED_SLB"
  | "FAILED_SLB_INTEREST"
  | "FAILED_SLB_PAYMENTS"
  | "FAILED_SLB_FX_OTHER"
  | "END_FAILED_SLB"
  | "NME_FV_RECEIVED"
  | "NME_FV_SURRENDERED"
  | "NME_BOOT_RECEIVED"
  | "NME_BOOT_PAID"
  | "NME_CARRYING_SURRENDERED"
  | "NME_GAIN_LOSS"
  | "OPERATING_INCOME";

const AUX_KEYS = new Set<SlbKey>(["OPERATING_INCOME"]);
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
    // RT49-11: Support currency-prefixed parentheses like `$(20)` or `€(15.5)`!
    const isParen = /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|HKD|SGD|NZD|MXN|BRL|INR|KRW|US|CA|HK|NZ|MX)?\s*[$€£¥₹₩]?\s*)?\(.*\)$/i.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s);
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

function isSlbContext(text: string): boolean {
  return /\b(?:asc\s*842-40|asc\s*845|ifrs\s*16\.?9[89]|ifrs\s*16\.?10[0-3]|sale[\s-]*(?:and[\s-]*)?leaseback|failed\s+sale[\s-]*leaseback|non[\s-]*monetary\s+exchange|slb\s+(?:transaction|schedule|financing))\b/i.test(
    text,
  );
}

function isIfrsContext(text: string): boolean {
  return /\b(?:ifrs\s*16|ifrs\b|ias\s*16|rights?\s+transferred)\b/i.test(text);
}

function isUsGaapContext(text: string): boolean {
  return /\b(?:asc\s*842|asc\s*845|us\s*gaap|u\.s\.\s*gaap)\b/i.test(text);
}

function detectRowScaleMultiplier(label: string, sheetScale: number): number {
  const local = inferScaleFromText(label);
  if (local !== 1) return local;
  return sheetScale;
}

function parseSlbPeriodOrder(label: string): { granularity: string; seq: number } | null {
  const pure = parsePureTemporalPeriod(label);
  if (pure) return { granularity: pure.granularity, seq: pure.seq };
  const trimmed = label.trim();
  // RT49-11: Support ISO dates (`2024-12-31`) AND `Year Ended December 31, 2025` / `As of Dec 31, 2025`!
  const iso = /^((?:19|20)\d{2})-(\d{2})-(\d{2})$/.exec(trimmed);
  if (iso) {
    return { granularity: `DATE_${Number(iso[2])}_${Number(iso[3])}`, seq: Number(iso[1]) };
  }
  const m = /^(?:(?:as\s+of|year\s+ended|fiscal\s+year\s+ended|for\s+the\s+year\s+ended|twelve\s+months\s+ended)\s+)?(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    trimmed,
  );
  if (m) {
    const monKey = m[1]!.slice(0, 3).toLowerCase();
    const monMap: Record<string, number> = {
      jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
    };
    return { granularity: `DATE_${monMap[monKey] ?? 12}_${Number(m[2])}`, seq: Number(m[3]) };
  }
  return null;
}

type ActiveSlbSection = "SLB" | "FAILED" | "NME" | undefined;

function classifySlbRow(rawLabel: string, activeSection?: ActiveSlbSection): SlbKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|revenue|total\s+revenue|ebitda|net\s+income|other\s+operating\s+expenses?)\b/i.test(l)) {
    return null;
  }
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();
  if (/%|\b(?:ratio|margin|pct|percent|multiple|days|months|years|rate|yield|bps|count|shares?)\b/i.test(lNoParen)) {
    return null;
  }

  // 1. Operating Income (auxiliary denominator for SLB Gain Earnings-Quality Watch)
  if (/^(?:operating\s+income|income\s+from\s+operations|operating\s+profit|ebit)$/i.test(lNoParen)) {
    return "OPERATING_INCOME";
  }

  // 2. Branch C: ASC 845 Non-Monetary Exchange (RT49-03 & RT49-05: exclude sale-leaseback rows, support FV Surrendered & Cash Paid (Boot)!)
  const isExplicitSlbRow = /\bsale[\s-]*(?:and[\s-]*)?leaseback\b/i.test(lNoParen);
  const isNmeRow = !isExplicitSlbRow && (/\b(?:non[\s-]*monetary|exchange|surrendered|boot)\b/i.test(lNoParen) || activeSection === "NME");
  if (isNmeRow) {
    if (/\b(?:cash\s+)?boot\s+received\b|\bcash\s+received\s+boot\b/i.test(lNoParen)) return "NME_BOOT_RECEIVED";
    if (/\b(?:cash\s+)?boot\s+paid\b|\bcash\s+paid\s+boot\b/i.test(lNoParen)) return "NME_BOOT_PAID";
    if (/\b(?:fair\s+value\s+of\s+(?:assets?|propert(?:y|ies)|equipment|buildings?)\s+received|assets?\s+received\s+fair\s+value)\b/i.test(lNoParen)) {
      return "NME_FV_RECEIVED";
    }
    if (/\b(?:fair\s+value\s+of\s+(?:assets?|propert(?:y|ies)|equipment|buildings?)\s+surrendered|assets?\s+surrendered\s+fair\s+value)\b/i.test(lNoParen)) {
      return "NME_FV_SURRENDERED";
    }
    if (/\b(?:carrying\s+(?:amount|value)\s+of\s+(?:assets?|propert(?:y|ies)|equipment|buildings?)\s+surrendered|(?:net\s+)?book\s+value\s+(?:of\s+(?:assets?|propert(?:y|ies))\s+)?surrendered)\b/i.test(lNoParen)) {
      return "NME_CARRYING_SURRENDERED";
    }
    if (/\b(?:gain|loss)\b/i.test(lNoParen) && (/\b(?:non[\s-]*monetary|exchange)\b/i.test(lNoParen) || activeSection === "NME")) {
      return "NME_GAIN_LOSS";
    }
  }

  // 3. Branch B: Failed Sale-Leaseback Financing Obligation Rollforward (ASC 842-40-25-5)
  const isFailedRow =
    /\b(?:failed\s+sale[\s-]*leaseback(?:\s+financing)?\s+obligation|sale[\s-]*leaseback\s+financing\s+obligation|lease\s+financing\s+obligation|financing\s+obligation)\b/i.test(lNoParen) ||
    activeSection === "FAILED";
  if (isFailedRow && !/\b(?:additional\s+financing|off[\s-]*market)\b/i.test(lNoParen)) {
    if (/\b(?:beginning|opening|start\s+of\s+period)\b/i.test(lNoParen)) return "BEG_FAILED_SLB";
    if (/\b(?:ending|closing|end\s+of\s+period)\b/i.test(lNoParen)) return "END_FAILED_SLB";
    if (/\b(?:new\s+(?:failed\s+)?(?:slb|sale[\s-]*leaseback|financing)\s+(?:proceeds|additions|obligations?)|proceeds\s+from\s+failed\s+sale[\s-]*leaseback)\b/i.test(lNoParen)) {
      return "NEW_FAILED_SLB";
    }
    if (/\b(?:interest\s+(?:accretion|expense|accrued))\b/i.test(lNoParen)) return "FAILED_SLB_INTEREST";
    if (/\b(?:lease\s+payments?|financing\s+payments?|principal\s+and\s+interest\s+payments?|cash\s+payments?\s+made)\b/i.test(lNoParen)) {
      return "FAILED_SLB_PAYMENTS";
    }
    // RT49-05: Never hijack "Other Operating Expenses" into FAILED_SLB_FX_OTHER!
    if (
      activeSection === "FAILED" &&
      /\b(?:fx|foreign\s+(?:currency|exchange)|translation|other\s+(?:adjustments?|changes?|activity|non[\s-]*cash)|fx\s*\/?\s*other)\b/i.test(
        lNoParen,
      )
    ) {
      return "FAILED_SLB_FX_OTHER";
    }
  }

  // 4. Branch A: True Sale-Leaseback (ASC 842-40 / IFRS 16.100)
  if (/\b(?:additional\s+financing\s+liability|off[\s-]*market\s+financing\s+liability|above[\s-]*market\s+financing)\b/i.test(lNoParen)) {
    return "SLB_OFFMKT_FINANCING";
  }
  if (/\b(?:prepaid\s+(?:lease\s+payment|rent)|off[\s-]*market\s+prepaid\s+rent|below[\s-]*market\s+prepayment)\b/i.test(lNoParen)) {
    return "SLB_OFFMKT_PREPAID";
  }
  if (/\b(?:initial\s+(?:right[\s-]*of[\s-]*use|rou)\s+asset|rou\s+asset\s+(?:recognized|retained))\b/i.test(lNoParen)) {
    return "SLB_INITIAL_ROU";
  }
  // RT49-01: Split Initial Lease Liability (already net of additional financing!) from Gross PV of Leaseback Payments!
  if (/\b(?:initial\s+lease(?:back)?\s+liability|leaseback\s+lease\s+liability)\b/i.test(lNoParen)) {
    return "SLB_INIT_LEASE_LIAB";
  }
  if (/\b(?:present\s+value\s+of\s+(?:minimum\s+)?lease(?:back)?\s+payments?|pv\s+of\s+(?:minimum\s+)?lease(?:back)?\s+payments?)\b/i.test(lNoParen)) {
    return "SLB_PV_LEASEBACK";
  }
  if (/\b(?:direct\s+selling\s+costs?|transaction\s+costs?\s+of\s+sale|brokerage\s+and\s+closing\s+costs?|selling\s+costs?)\b/i.test(lNoParen)) {
    return "SLB_SELLING_COSTS";
  }
  // RT49-04: Exclude Deferred / Unrecognized Gain on Sale-Leaseback!
  if (
    /\b(?:recognized\s+(?:gain|loss)|(?:net\s+)?(?:gain|loss)(?:\s*\/\s*loss)?\s+on\s+sale[\s-]*(?:and[\s-]*)?leaseback|sale[\s-]*leaseback\s+(?:gain|loss))\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:deferred|unrecognized|amortization\s+of)\b/i.test(lNoParen)
  ) {
    return "SLB_GAIN_LOSS";
  }
  if (
    /\b(?:carrying\s+(?:amount|value)\s+of\s+(?:assets?|propert(?:y|ies)|buildings?|aircraft|facilit(?:y|ies)|equipment)\s+sold|(?:net\s+)?book\s+value\s+(?:of\s+(?:assets?|propert(?:y|ies)|buildings?|aircraft|facilit(?:y|ies)|equipment)\s+)?sold|assets?\s+carrying\s+(?:amount|value))\b/i.test(
      lNoParen,
    )
  ) {
    return "SLB_CARRYING_AMT";
  }
  // RT49-03: Negative lookahead prevents hijacking "Fair Value of Asset Surrendered" / "Received"!
  if (
    /\b(?:fair\s+value\s+of\s+(?:assets?|propert(?:y|ies)|buildings?|aircraft|facilit(?:y|ies)|equipment)(?:\s+sold)?(?!\s+(?:surrendered|received))|appraised\s+fair\s+value|assets?\s+fair\s+value(?!\s+(?:surrendered|received)))\b/i.test(
      lNoParen,
    )
  ) {
    return "SLB_FAIR_VALUE";
  }
  if (
    /\b(?:(?:gross\s+|net\s+)?sale[\s-]*(?:and[\s-]*)?leaseback\s+(?:sale\s+)?(?:price|proceeds)|(?:gross\s+|net\s+)?proceeds\s+from\s+sale[\s-]*(?:and[\s-]*)?leaseback|sale\s+price|gross\s+cash\s+proceeds\s+from\s+sale[\s-]*leaseback|contractual\s+sale\s+price)\b/i.test(
      lNoParen,
    ) &&
    !/\bfailed\b/i.test(lNoParen)
  ) {
    return "SLB_SALE_PRICE";
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: SlbCellRef;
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
      if (parseSlbPeriodOrder(text)) {
        periods.push({ col: c, label: text });
      }
    }
    if (periods.length > bestPeriods.length) {
      bestRow = r;
      bestPeriods = periods;
      // RT49-11: Scan columns 0..periods[0].col - 1 to find the densest text label column (supports indented col B schedules!)
      const firstPeriodCol = periods[0]!.col;
      if (firstPeriodCol <= 0) {
        bestLabelCol = 1;
      } else {
        let bestCol = 0;
        let bestCount = -1;
        for (let lc = 0; lc < firstPeriodCol; lc++) {
          let cnt = 0;
          for (let rr = r + 1; rr < Math.min(sheet.rowCount, r + 40); rr++) {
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

function emptyReport(sourceName: string, currency: string, warnings: string[]): SlbAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 842-40 / ASC 845",
      periodCount: 0,
      hasTrueSlb: false,
      hasFailedSlb: false,
      hasNonMonetaryExchange: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runSaleLeasebackAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: SlbAuditOptions,
): SlbAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: SlbAuditCheck[] = [];
  const schedule: SlbPeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<SlbAuditCheck, "id">) => {
    checks.push({ id: `SLB-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasTrueSlb = false;
  let hasFailedSlb = false;
  let hasNonMonetaryExchange = false;
  let hasAnyIfrs = false;
  let hasAnyGaap = false;
  let primaryCurrency: string | null = opts?.currency?.toUpperCase() ?? null;
  let primarySheetName: string | null = null;
  const seenCurrencies = new Set<string>();

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    // Strict 0..headerRow banner scan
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
    const sheetContext = isSlbContext(bannerText);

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

    const matchedRows: Array<{ row: number; label: string; key: SlbKey }> = [];
    const distinctKeys = new Set<SlbKey>();
    let activeSection: ActiveSlbSection = /\bfailed\s+sale[\s-]*leaseback\b/i.test(bannerText)
      ? "FAILED"
      : /\bnon[\s-]*monetary\b/i.test(bannerText) && !/\bsale[\s-]*leaseback\b/i.test(bannerText)
        ? "NME"
        : undefined;

    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      if (!lblCell) {
        // RT49-05: Clear sticky section on blank separator rows!
        activeSection = undefined;
        continue;
      }
      const lbl = String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim();
      if (!lbl) {
        activeSection = undefined;
        continue;
      }

      if (/\b(?:failed\s+sale[\s-]*leaseback|financing\s+obligation\s+rollforward)\b/i.test(lbl)) {
        activeSection = "FAILED";
      } else if (/\b(?:non[\s-]*monetary\s+exchange|asc\s*845)\b/i.test(lbl)) {
        activeSection = "NME";
      } else if (/\b(?:true\s+sale[\s-]*leaseback|sale[\s-]*(?:and[\s-]*)?leaseback\s+transaction)\b/i.test(lbl)) {
        activeSection = "SLB";
      }

      const key = classifySlbRow(lbl, activeSection);
      if (key) {
        if (key === "BEG_FAILED_SLB" || key === "END_FAILED_SLB") activeSection = "FAILED";
        else if (key === "NME_FV_RECEIVED" || key === "NME_FV_SURRENDERED" || key === "NME_CARRYING_SURRENDERED") activeSection = "NME";
        else if (key === "SLB_SALE_PRICE" || key === "SLB_FAIR_VALUE" || key === "SLB_CARRYING_AMT" || key === "SLB_GAIN_LOSS") activeSection = "SLB";
        matchedRows.push({ row: r, label: lbl, key });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("SLB_SALE_PRICE") ||
      distinctKeys.has("SLB_GAIN_LOSS") ||
      distinctKeys.has("BEG_FAILED_SLB") ||
      distinctKeys.has("END_FAILED_SLB") ||
      distinctKeys.has("NME_FV_RECEIVED") ||
      distinctKeys.has("NME_FV_SURRENDERED") ||
      distinctKeys.has("NME_CARRYING_SURRENDERED");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetScale = inferScaleFromText(bannerText);
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetIfrs = isIfrsContext(bannerText);
    const sheetGaap = isUsGaapContext(bannerText);
    // RT49-12: Warn explicitly when a single sheet banner mentions BOTH ASC 842 and IFRS 16!
    if (sheetIfrs && sheetGaap) {
      warnings.push(
        `Sheet "${sheet.name}" banner references both US GAAP (ASC 842) and IFRS 16 — defaulting to US GAAP ASC 842-40 full-gain basis; split standards onto separate tabs for IFRS 16.100(a) partial-gain verification.`,
      );
    }
    const useIfrs = sheetIfrs && !sheetGaap;
    if (useIfrs) hasAnyIfrs = true;
    else hasAnyGaap = true;
    const stdTag = useIfrs ? "IFRS 16" : "ASC 842-40";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * sheetScale, 1);
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; m: Map<SlbKey, ExtractedCell>; errKeys: Set<SlbKey> }> = [];
    for (const pc of periodCols) {
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<SlbKey, ExtractedCell>();
      const errKeys = new Set<SlbKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "SLB_EVAL_ERROR",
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
        const val = rawNum * detectRowScaleMultiplier(mr.label, sheetScale);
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
      periodSnapshots.push({ period, m, errKeys });
    }

    // Chronological carryforward lookup for Failed SLB Financing Obligation
    const chronoSnapshots = [...periodSnapshots].sort((a, b) => {
      const pa = parseSlbPeriodOrder(a.period);
      const pb = parseSlbPeriodOrder(b.period);
      if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
      return 0;
    });
    const prevFailedByPeriod = new Map<string, { period: string; val: number; ref: SlbCellRef }>();
    for (let i = 1; i < chronoSnapshots.length; i++) {
      const prev = chronoSnapshots[i - 1]!;
      const cur = chronoSnapshots[i]!;
      const pp = parseSlbPeriodOrder(prev.period);
      const cp = parseSlbPeriodOrder(cur.period);
      if (pp && cp && pp.granularity === cp.granularity && cp.seq === pp.seq + 1) {
        const pEnd = prev.m.get("END_FAILED_SLB");
        if (pEnd && !prev.errKeys.has("END_FAILED_SLB")) {
          prevFailedByPeriod.set(cur.period, { period: prev.period, val: pEnd.value, ref: pEnd.ref });
        }
      }
    }

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: SlbKey[]) => keys.some((k) => errKeys.has(k));
      const hasCoreInPeriod = Array.from(m.keys()).some((k) => !AUX_KEYS.has(k));

      const salePrice = m.get("SLB_SALE_PRICE");
      const assetFv = m.get("SLB_FAIR_VALUE");
      const carrying = m.get("SLB_CARRYING_AMT");
      const sellCosts = m.get("SLB_SELLING_COSTS");
      const pvLease = m.get("SLB_PV_LEASEBACK");
      const initLeaseLiab = m.get("SLB_INIT_LEASE_LIAB");
      const offFin = m.get("SLB_OFFMKT_FINANCING");
      const offPrepaid = m.get("SLB_OFFMKT_PREPAID");
      const initRou = m.get("SLB_INITIAL_ROU");
      const slbGainRaw = m.get("SLB_GAIN_LOSS");
      // RT49-11: Normalize unsigned positive value on explicit loss-only row (`Loss on Sale-Leaseback`)!
      const slbGain = slbGainRaw
        ? /\bloss\b/i.test(slbGainRaw.label) && !/\bgain\b/i.test(slbGainRaw.label) && slbGainRaw.value > 0
          ? { ...slbGainRaw, value: -slbGainRaw.value }
          : slbGainRaw
        : undefined;

      const begFailed = m.get("BEG_FAILED_SLB");
      const newFailed = m.get("NEW_FAILED_SLB");
      const intFailed = m.get("FAILED_SLB_INTEREST");
      const payFailed = m.get("FAILED_SLB_PAYMENTS");
      const fxFailed = m.get("FAILED_SLB_FX_OTHER");
      const endFailed = m.get("END_FAILED_SLB");

      const nmeFvRec = m.get("NME_FV_RECEIVED");
      const nmeFvSur = m.get("NME_FV_SURRENDERED");
      const nmeBootRec = m.get("NME_BOOT_RECEIVED");
      const nmeBootPaid = m.get("NME_BOOT_PAID");
      const nmeCarrySur = m.get("NME_CARRYING_SURRENDERED");
      const nmeGainRaw = m.get("NME_GAIN_LOSS");
      const nmeGain = nmeGainRaw
        ? /\bloss\b/i.test(nmeGainRaw.label) && !/\bgain\b/i.test(nmeGainRaw.label) && nmeGainRaw.value > 0
          ? { ...nmeGainRaw, value: -nmeGainRaw.value }
          : nmeGainRaw
        : undefined;

      const opInc = m.get("OPERATING_INCOME");

      if (hasCoreInPeriod) {
        schedule.push({
          sheet: sheet.name,
          currency: sheetCurrency,
          period,
          periodIndex: schedule.length,
          salePrice: salePrice?.value,
          assetFairValue: assetFv?.value,
          assetCarryingAmount: carrying?.value,
          directSellingCosts: sellCosts?.value,
          pvLeasebackPayments: pvLease?.value ?? initLeaseLiab?.value,
          offMarketFinancingLiab: offFin?.value,
          offMarketPrepaidRent: offPrepaid?.value,
          initialRouAsset: initRou?.value,
          recognizedGainLoss: slbGain?.value,
          begFailedSlbOblig: begFailed?.value,
          newFailedSlbProceeds: newFailed?.value,
          failedSlbInterest: intFailed?.value,
          failedSlbPayments: payFailed?.value,
          failedSlbFxOther: fxFailed?.value,
          endFailedSlbOblig: endFailed?.value,
          nmeFvReceived: nmeFvRec?.value,
          nmeBootReceived: nmeBootRec?.value,
          nmeBootPaid: nmeBootPaid?.value,
          nmeCarryingSurrendered: nmeCarrySur?.value,
          nmeGainLoss: nmeGain?.value,
          operatingIncome: opInc?.value,
          refs: Array.from(m.values()).map((v) => v.ref),
        });
      }

      // Domain-Bound Guards
      const checkNonNeg = (cell: ExtractedCell | undefined, key: SlbKey, kind: SlbCheckKind, name: string) => {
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

      checkNonNeg(salePrice, "SLB_SALE_PRICE", "SLB_GAIN_LOSS_PROOF", "Sale-Leaseback Sale Price");
      checkNonNeg(assetFv, "SLB_FAIR_VALUE", "SLB_GAIN_LOSS_PROOF", "Asset Fair Value");
      checkNonNeg(carrying, "SLB_CARRYING_AMT", "SLB_GAIN_LOSS_PROOF", "Asset Carrying Amount");
      checkNonNeg(pvLease, "SLB_PV_LEASEBACK", "SLB_IFRS_ROU_PROOF", "PV of Leaseback Payments");
      checkNonNeg(initLeaseLiab, "SLB_INIT_LEASE_LIAB", "SLB_IFRS_ROU_PROOF", "Initial Lease Liability");
      checkNonNeg(initRou, "SLB_INITIAL_ROU", "SLB_IFRS_ROU_PROOF", "Initial ROU Asset");
      // RT49-06: Enforce non-negative domain bounds on off-market liabilities/prepaids, new failed SLB proceeds, interest & boot received!
      checkNonNeg(offFin, "SLB_OFFMKT_FINANCING", "SLB_OFF_MARKET_PROOF", "Additional Financing Liability");
      checkNonNeg(offPrepaid, "SLB_OFFMKT_PREPAID", "SLB_OFF_MARKET_PROOF", "Prepaid Lease Payment");
      checkNonNeg(begFailed, "BEG_FAILED_SLB", "SLB_FAILED_FINANCING_PROOF", "Beginning Failed SLB Financing Obligation");
      checkNonNeg(newFailed, "NEW_FAILED_SLB", "SLB_FAILED_FINANCING_PROOF", "New Failed SLB Proceeds");
      checkNonNeg(intFailed, "FAILED_SLB_INTEREST", "SLB_FAILED_FINANCING_PROOF", "Failed SLB Interest Accretion");
      checkNonNeg(endFailed, "END_FAILED_SLB", "SLB_FAILED_FINANCING_PROOF", "Ending Failed SLB Financing Obligation");
      checkNonNeg(nmeFvRec, "NME_FV_RECEIVED", "SLB_NONMONETARY_EXCHANGE_PROOF", "Fair Value of Asset Received");
      checkNonNeg(nmeFvSur, "NME_FV_SURRENDERED", "SLB_NONMONETARY_EXCHANGE_PROOF", "Fair Value of Asset Surrendered");
      checkNonNeg(nmeBootRec, "NME_BOOT_RECEIVED", "SLB_NONMONETARY_EXCHANGE_PROOF", "Cash Boot Received");
      checkNonNeg(nmeCarrySur, "NME_CARRYING_SURRENDERED", "SLB_NONMONETARY_EXCHANGE_PROOF", "Carrying Amount of Asset Surrendered");

      // RT49-07: Non-positive Fair Value on a positive Sale-Leaseback is an explicit RED domain error!
      const zeroFvDomainErr = Boolean(
        !hasErr("SLB_SALE_PRICE", "SLB_FAIR_VALUE") && salePrice && assetFv && salePrice.value > moneyTol && assetFv.value >= 0 && assetFv.value <= moneyTol,
      );
      if (zeroFvDomainErr && salePrice && assetFv) {
        hasTrueSlb = true;
        pushCheck({
          kind: "SLB_OFF_MARKET_PROOF",
          accountKey: "SLB_ZERO_FAIR_VALUE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Zero Asset Fair Value on Positive Sale-Leaseback (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `> ${zeroCcy}`,
          formattedActual: fmtCurrency(assetFv.value, sheetCurrency),
          detail: `Asset Fair Value (${fmtCurrency(assetFv.value, sheetCurrency)}) must be positive when Sale Price is ${fmtCurrency(salePrice.value, sheetCurrency)}.`,
          refs: [assetFv.ref, salePrice.ref],
        });
      }

      // ── CHECK 1: Off-Market Sale-Leaseback Financing / Prepaid Rent Proof (ASC 842-40-30-2 / IFRS 16.101) ──
      if (!hasErr("SLB_SALE_PRICE", "SLB_FAIR_VALUE") && salePrice && assetFv && salePrice.value >= 0 && assetFv.value > moneyTol) {
        const diffPriceFv = salePrice.value - assetFv.value;
        // RT49-06: Do NOT wrap offFin/offPrepaid in Math.abs() — negative values already fail domain guard!
        if (offFin && !hasErr("SLB_OFFMKT_FINANCING") && offFin.value >= -moneyTol) {
          hasTrueSlb = true;
          const expFin = Math.max(0, diffPriceFv);
          const ok = Math.abs(offFin.value - expFin) <= moneyTol;
          pushCheck({
            kind: "SLB_OFF_MARKET_PROOF",
            accountKey: "SLB_OFFMKT_FINANCING_PROOF",
            sheet: sheet.name,
            period,
            title: ok ? `${stdTag} Above-Market Financing Liability Proof (${period})` : `${stdTag} Above-Market Financing Liability Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expFin,
            actualValue: offFin.value,
            formattedExpected: fmtCurrency(expFin, sheetCurrency),
            formattedActual: fmtCurrency(offFin.value, sheetCurrency),
            detail: ok
              ? `Excess Sale Price over Fair Value (${fmtCurrency(salePrice.value, sheetCurrency)} − ${fmtCurrency(assetFv.value, sheetCurrency)}) ties to Additional Financing Liability (${fmtCurrency(offFin.value, sheetCurrency)}).`
              : `Expected Additional Financing Liability ${fmtCurrency(expFin, sheetCurrency)}, but schedule reports ${fmtCurrency(offFin.value, sheetCurrency)}.`,
            refs: [salePrice.ref, assetFv.ref, offFin.ref],
          });
        }
        if (offPrepaid && !hasErr("SLB_OFFMKT_PREPAID") && offPrepaid.value >= -moneyTol) {
          hasTrueSlb = true;
          const expPre = Math.max(0, -diffPriceFv);
          const ok = Math.abs(offPrepaid.value - expPre) <= moneyTol;
          pushCheck({
            kind: "SLB_OFF_MARKET_PROOF",
            accountKey: "SLB_OFFMKT_PREPAID_PROOF",
            sheet: sheet.name,
            period,
            title: ok ? `${stdTag} Below-Market Prepaid Rent Adjustment Proof (${period})` : `${stdTag} Below-Market Prepaid Rent Adjustment Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expPre,
            actualValue: offPrepaid.value,
            formattedExpected: fmtCurrency(expPre, sheetCurrency),
            formattedActual: fmtCurrency(offPrepaid.value, sheetCurrency),
            detail: ok
              ? `Below-market shortfall (${fmtCurrency(assetFv.value, sheetCurrency)} − ${fmtCurrency(salePrice.value, sheetCurrency)}) ties to Prepaid Lease Payment (${fmtCurrency(offPrepaid.value, sheetCurrency)}).`
              : `Expected Prepaid Lease Payment ${fmtCurrency(expPre, sheetCurrency)}, but schedule reports ${fmtCurrency(offPrepaid.value, sheetCurrency)}.`,
            refs: [assetFv.ref, salePrice.ref, offPrepaid.ref],
          });
        }
        // RT49-12: Flag missing off-market financing/prepaid row when Sale Price != Fair Value!
        if (diffPriceFv > moneyTol && !offFin) {
          hasTrueSlb = true;
          pushCheck({
            kind: "SLB_QUALITY_WATCH",
            accountKey: "SLB_MISSING_OFF_MARKET_ADJ_WATCH",
            sheet: sheet.name,
            period,
            title: `Missing Above-Market Financing Liability Disclosure (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: diffPriceFv,
            actualValue: 0,
            formattedExpected: fmtCurrency(diffPriceFv, sheetCurrency),
            formattedActual: "Omitted",
            detail: `Sale Price (${fmtCurrency(salePrice.value, sheetCurrency)}) exceeds Fair Value (${fmtCurrency(assetFv.value, sheetCurrency)}) by ${fmtCurrency(diffPriceFv, sheetCurrency)}, but no Additional Financing Liability line was disclosed.`,
            refs: [salePrice.ref, assetFv.ref],
          });
        } else if (-diffPriceFv > moneyTol && !offPrepaid) {
          hasTrueSlb = true;
          pushCheck({
            kind: "SLB_QUALITY_WATCH",
            accountKey: "SLB_MISSING_OFF_MARKET_ADJ_WATCH",
            sheet: sheet.name,
            period,
            title: `Missing Below-Market Prepaid Lease Payment Disclosure (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: -diffPriceFv,
            actualValue: 0,
            formattedExpected: fmtCurrency(-diffPriceFv, sheetCurrency),
            formattedActual: "Omitted",
            detail: `Sale Price (${fmtCurrency(salePrice.value, sheetCurrency)}) is below Fair Value (${fmtCurrency(assetFv.value, sheetCurrency)}) by ${fmtCurrency(-diffPriceFv, sheetCurrency)}, but no Prepaid Lease Payment adjustment was disclosed.`,
            refs: [salePrice.ref, assetFv.ref],
          });
        }
      }

      // Compute IFRS 16.100(a) retained lease PV helper (RT49-01: never double-deduct financing when using Initial Lease Liability!)
      const computeIfrsAdjLeasePv = (): { rawAdj: number; clamped: number; ref: SlbCellRef } | null => {
        if (!assetFv || assetFv.value <= moneyTol) return null;
        if (initLeaseLiab && !hasErr("SLB_INIT_LEASE_LIAB") && initLeaseLiab.value >= 0) {
          // Initial Lease Liability is ALREADY net of above-market financing; only add below-market prepaid rent!
          const belowMktPrepaid = salePrice && assetFv.value > salePrice.value ? assetFv.value - salePrice.value : 0;
          const rawAdj = initLeaseLiab.value + belowMktPrepaid;
          return { rawAdj, clamped: Math.max(0, Math.min(assetFv.value, rawAdj)), ref: initLeaseLiab.ref };
        }
        if (pvLease && !hasErr("SLB_PV_LEASEBACK") && pvLease.value >= 0) {
          // Gross PV of contractual leaseback payments: subtract above-market financing or add below-market prepaid rent!
          const offMarketAdj = salePrice ? assetFv.value - salePrice.value : 0;
          const rawAdj = pvLease.value + offMarketAdj;
          return { rawAdj, clamped: Math.max(0, Math.min(assetFv.value, rawAdj)), ref: pvLease.ref };
        }
        return null;
      };
      const ifrsLeasePv = useIfrs ? computeIfrsAdjLeasePv() : null;
      // RT49-12: Warn if adjusted leaseback PV exceeds 100% of Asset Fair Value!
      if (ifrsLeasePv && assetFv && ifrsLeasePv.rawAdj > assetFv.value + moneyTol) {
        hasTrueSlb = true;
        pushCheck({
          kind: "SLB_QUALITY_WATCH",
          accountKey: "SLB_PV_EXCEEDS_FV_WATCH",
          sheet: sheet.name,
          period,
          title: `IFRS 16 Leaseback PV Exceeds Asset Fair Value (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: assetFv.value,
          actualValue: ifrsLeasePv.rawAdj,
          formattedExpected: `<= ${fmtCurrency(assetFv.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(ifrsLeasePv.rawAdj, sheetCurrency),
          detail: `Adjusted Leaseback PV (${fmtCurrency(ifrsLeasePv.rawAdj, sheetCurrency)}) exceeds Asset Fair Value (${fmtCurrency(assetFv.value, sheetCurrency)}) — verify whether seller-lessee retained 100% control (failed sale-leaseback under IFRS 16.103).`,
          refs: [ifrsLeasePv.ref, assetFv.ref],
        });
      }

      // ── CHECK 2: True Sale-Leaseback Recognized Gain/(Loss) Proof (US GAAP Full vs IFRS 16.100(a) Partial!) ──
      const proceedsBase = assetFv ?? salePrice;
      if (
        !zeroFvDomainErr &&
        !hasErr("SLB_SALE_PRICE", "SLB_FAIR_VALUE", "SLB_CARRYING_AMT", "SLB_SELLING_COSTS", "SLB_PV_LEASEBACK", "SLB_INIT_LEASE_LIAB", "SLB_GAIN_LOSS") &&
        proceedsBase &&
        carrying &&
        slbGain &&
        proceedsBase.value >= 0 &&
        carrying.value >= 0
      ) {
        hasTrueSlb = true;
        const costsMag = Math.abs(sellCosts?.value ?? 0);
        const totalGain = proceedsBase.value - carrying.value - costsMag;

        // RT49-02: NEVER silently fall back to US GAAP full-gain under IFRS 16 when FV or PV/Lease Liability is missing!
        if (useIfrs && (!ifrsLeasePv || !assetFv || assetFv.value <= moneyTol)) {
          pushCheck({
            kind: "SLB_QUALITY_WATCH",
            accountKey: "SLB_IFRS_MISSING_RETAINED_INPUTS",
            sheet: sheet.name,
            period,
            title: `IFRS 16.100(a) Partial-Gain Verification Incomplete — Missing Fair Value or Leaseback PV (${period})`,
            status: "WARNING",
            severity: "AMBER",
            formattedExpected: "Asset Fair Value + PV of Leaseback Payments / Initial Lease Liability",
            formattedActual: fmtCurrency(slbGain.value, sheetCurrency),
            detail: `IFRS 16.100(a) prohibits full-gain recognition; provide both Asset Fair Value and PV of Leaseback Payments (or Initial Lease Liability) to verify rights-transferred gain.`,
            refs: [salePrice?.ref, assetFv?.ref, carrying.ref, slbGain.ref].filter((x): x is SlbCellRef => Boolean(x)),
          });
        } else {
          let expGain = totalGain;
          let detailRule = "Full Gain/(Loss) under ASC 842-40-30-1";
          if (useIfrs && ifrsLeasePv && assetFv && assetFv.value > moneyTol) {
            const retainedRatio = ifrsLeasePv.clamped / assetFv.value;
            expGain = totalGain * (1 - retainedRatio);
            detailRule = `IFRS 16.100(a) Rights-Transferred Gain (${fmtPct(1 - retainedRatio)} transferred of ${fmtCurrency(totalGain, sheetCurrency)} total)`;
          }

          const ok = Math.abs(slbGain.value - expGain) <= moneyTol;
          pushCheck({
            kind: "SLB_GAIN_LOSS_PROOF",
            accountKey: "SLB_RECOGNIZED_GAIN_LOSS",
            sheet: sheet.name,
            period,
            title: ok ? `${stdTag} Sale-Leaseback Gain/(Loss) Proof (${period})` : `${stdTag} Sale-Leaseback Gain/(Loss) Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expGain,
            actualValue: slbGain.value,
            formattedExpected: fmtCurrency(expGain, sheetCurrency),
            formattedActual: fmtCurrency(slbGain.value, sheetCurrency),
            detail: ok
              ? `${detailRule} ties to Recognized Gain/(Loss) (${fmtCurrency(slbGain.value, sheetCurrency)}).`
              : `Expected Recognized Gain/(Loss) ${fmtCurrency(expGain, sheetCurrency)} (${detailRule}), but schedule reports ${fmtCurrency(slbGain.value, sheetCurrency)}.`,
            refs: [salePrice?.ref, assetFv?.ref, carrying.ref, sellCosts?.ref, ifrsLeasePv?.ref, slbGain.ref].filter(
              (x): x is SlbCellRef => Boolean(x),
            ),
          });
        }
      }

      // ── CHECK 3: IFRS 16.100(a) Initial ROU Asset Proportionate Carrying-Amount Proof ──
      if (
        useIfrs &&
        !zeroFvDomainErr &&
        ifrsLeasePv &&
        !hasErr("SLB_CARRYING_AMT", "SLB_FAIR_VALUE", "SLB_PV_LEASEBACK", "SLB_INIT_LEASE_LIAB", "SLB_SALE_PRICE", "SLB_INITIAL_ROU") &&
        carrying &&
        assetFv &&
        initRou &&
        assetFv.value > moneyTol &&
        carrying.value >= 0 &&
        initRou.value >= 0
      ) {
        hasTrueSlb = true;
        const expRou = carrying.value * (ifrsLeasePv.clamped / assetFv.value);
        const ok = Math.abs(initRou.value - expRou) <= moneyTol;
        pushCheck({
          kind: "SLB_IFRS_ROU_PROOF",
          accountKey: "SLB_IFRS_INITIAL_ROU",
          sheet: sheet.name,
          period,
          title: ok ? `IFRS 16.100(a) Initial ROU Asset Proof (${period})` : `IFRS 16.100(a) Initial ROU Asset Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expRou,
          actualValue: initRou.value,
          formattedExpected: fmtCurrency(expRou, sheetCurrency),
          formattedActual: fmtCurrency(initRou.value, sheetCurrency),
          detail: ok
            ? `Carrying Amount (${fmtCurrency(carrying.value, sheetCurrency)}) × Retained Proportion (${fmtPct(ifrsLeasePv.clamped / assetFv.value)}) ties to Initial ROU Asset (${fmtCurrency(initRou.value, sheetCurrency)}).`
            : `Expected IFRS 16.100(a) Initial ROU Asset ${fmtCurrency(expRou, sheetCurrency)}, but schedule reports ${fmtCurrency(initRou.value, sheetCurrency)}.`,
          refs: [carrying.ref, assetFv.ref, ifrsLeasePv.ref, initRou.ref],
        });
      }

      // ── CHECK 4: Failed Sale-Leaseback Financing Obligation Rollforward (ASC 842-40-25-5) ──
      if (
        !hasErr("BEG_FAILED_SLB", "NEW_FAILED_SLB", "FAILED_SLB_INTEREST", "FAILED_SLB_PAYMENTS", "FAILED_SLB_FX_OTHER", "END_FAILED_SLB") &&
        begFailed &&
        endFailed &&
        begFailed.value >= 0 &&
        endFailed.value >= 0 &&
        (!newFailed || newFailed.value >= -moneyTol) &&
        (!intFailed || intFailed.value >= -moneyTol) &&
        (newFailed || intFailed || payFailed || fxFailed)
      ) {
        hasFailedSlb = true;
        const expEnd =
          begFailed.value +
          (newFailed?.value ?? 0) +
          (intFailed?.value ?? 0) -
          Math.abs(payFailed?.value ?? 0) +
          (fxFailed?.value ?? 0);
        const ok = Math.abs(endFailed.value - expEnd) <= moneyTol;
        pushCheck({
          kind: "SLB_FAILED_FINANCING_PROOF",
          accountKey: "FAILED_SLB_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Failed Sale-Leaseback Financing Obligation Rollforward Proof (${period})` : `${stdTag} Failed Sale-Leaseback Financing Obligation Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEnd,
          actualValue: endFailed.value,
          formattedExpected: fmtCurrency(expEnd, sheetCurrency),
          formattedActual: fmtCurrency(endFailed.value, sheetCurrency),
          detail: ok
            ? `Beg Obligation (${fmtCurrency(begFailed.value, sheetCurrency)})${newFailed ? ` + New (${fmtCurrency(newFailed.value, sheetCurrency)})` : ""} + Interest (${fmtCurrency(Math.abs(intFailed?.value ?? 0), sheetCurrency)}) − Payments (${fmtCurrency(Math.abs(payFailed?.value ?? 0), sheetCurrency)}) ties to End Obligation (${fmtCurrency(endFailed.value, sheetCurrency)}).`
            : `Expected Ending Failed SLB Financing Obligation ${fmtCurrency(expEnd, sheetCurrency)}, but schedule reports ${fmtCurrency(endFailed.value, sheetCurrency)}.`,
          refs: [begFailed.ref, newFailed?.ref, intFailed?.ref, payFailed?.ref, fxFailed?.ref, endFailed.ref].filter(
            (x): x is SlbCellRef => Boolean(x),
          ),
        });
      }

      // Chronological Carryforward for Failed SLB Financing Obligation
      const prevF = prevFailedByPeriod.get(period);
      if (prevF && begFailed && !hasErr("BEG_FAILED_SLB")) {
        hasFailedSlb = true;
        const ok = Math.abs(begFailed.value - prevF.val) <= moneyTol;
        pushCheck({
          kind: "SLB_FAILED_FINANCING_PROOF",
          accountKey: "FAILED_SLB_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok
            ? `Failed SLB Financing Obligation Carryforward Proof (${prevF.period} -> ${period})`
            : `Failed SLB Financing Obligation Carryforward Break (${prevF.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevF.val,
          actualValue: begFailed.value,
          formattedExpected: fmtCurrency(prevF.val, sheetCurrency),
          formattedActual: fmtCurrency(begFailed.value, sheetCurrency),
          detail: ok
            ? `Beginning Failed SLB Obligation (${fmtCurrency(begFailed.value, sheetCurrency)}) ties to prior Ending balance (${prevF.period}).`
            : `Beginning Failed SLB Obligation (${fmtCurrency(begFailed.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevF.val, sheetCurrency)}).`,
          refs: [prevF.ref, begFailed.ref],
        });
      }

      // ── CHECK 5: ASC 845 Non-Monetary Exchange & Cash Boot Gain/(Loss) Proof (RT49-03: Primary FV Surrendered & Secondary FV Received!) ──
      if (
        !hasErr("NME_FV_RECEIVED", "NME_FV_SURRENDERED", "NME_BOOT_RECEIVED", "NME_BOOT_PAID", "NME_CARRYING_SURRENDERED", "NME_GAIN_LOSS") &&
        (nmeFvSur || nmeFvRec) &&
        nmeCarrySur &&
        nmeGain &&
        nmeCarrySur.value >= 0 &&
        (!nmeFvSur || nmeFvSur.value >= 0) &&
        (!nmeFvRec || nmeFvRec.value >= 0)
      ) {
        hasNonMonetaryExchange = true;
        const bootRecMag = Math.abs(nmeBootRec?.value ?? 0);
        const bootPaidMag = Math.abs(nmeBootPaid?.value ?? 0);
        // ASC 845-10-30-1 primary basis: Gain/(Loss) = Fair Value of Asset Surrendered - Carrying Amount Surrendered!
        // Secondary basis (when FV Received is more clearly evident): FV Received + Boot Received - Boot Paid - Carrying Surrendered!
        const useSurrendered = Boolean(nmeFvSur);
        const expNmeGain = useSurrendered
          ? nmeFvSur!.value - nmeCarrySur.value
          : nmeFvRec!.value + bootRecMag - bootPaidMag - nmeCarrySur.value;
        const ok = Math.abs(nmeGain.value - expNmeGain) <= moneyTol;
        pushCheck({
          kind: "SLB_NONMONETARY_EXCHANGE_PROOF",
          accountKey: "NME_EXCHANGE_GAIN_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 845 Non-Monetary Exchange Gain/(Loss) Proof (${period})` : `ASC 845 Non-Monetary Exchange Gain/(Loss) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNmeGain,
          actualValue: nmeGain.value,
          formattedExpected: fmtCurrency(expNmeGain, sheetCurrency),
          formattedActual: fmtCurrency(nmeGain.value, sheetCurrency),
          detail: ok
            ? useSurrendered
              ? `FV Surrendered (${fmtCurrency(nmeFvSur!.value, sheetCurrency)}) − Carrying Surrendered (${fmtCurrency(nmeCarrySur.value, sheetCurrency)}) ties to Exchange Gain/(Loss) (${fmtCurrency(nmeGain.value, sheetCurrency)}).`
              : `FV Received (${fmtCurrency(nmeFvRec!.value, sheetCurrency)})${nmeBootRec ? ` + Boot Rec (${fmtCurrency(bootRecMag, sheetCurrency)})` : ""}${nmeBootPaid ? ` − Boot Paid (${fmtCurrency(bootPaidMag, sheetCurrency)})` : ""} − Carrying Surrendered (${fmtCurrency(nmeCarrySur.value, sheetCurrency)}) ties to Exchange Gain/(Loss) (${fmtCurrency(nmeGain.value, sheetCurrency)}).`
            : `Expected Non-Monetary Exchange Gain/(Loss) ${fmtCurrency(expNmeGain, sheetCurrency)}, but schedule reports ${fmtCurrency(nmeGain.value, sheetCurrency)}.`,
          refs: [nmeFvSur?.ref, nmeFvRec?.ref, nmeBootRec?.ref, nmeBootPaid?.ref, nmeCarrySur.ref, nmeGain.ref].filter(
            (x): x is SlbCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 6: Institutional Deal-Quality & Credit-Covenant Risk Watches (AMBER — all independent!) ──
      // 6A. Off-Market Sale-Leaseback Distortion Watch (|Sale Price - FV| / FV > 10%)
      if (!hasErr("SLB_SALE_PRICE", "SLB_FAIR_VALUE") && salePrice && assetFv && assetFv.value > moneyTol) {
        const spreadPct = Math.abs(salePrice.value - assetFv.value) / assetFv.value;
        if (spreadPct > 0.10) {
          hasTrueSlb = true;
          pushCheck({
            kind: "SLB_QUALITY_WATCH",
            accountKey: "SLB_OFF_MARKET_DISTORTION_WATCH",
            sheet: sheet.name,
            period,
            title: `Off-Market Sale-Leaseback Pricing Distortion Watch (${fmtPct(spreadPct)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.10,
            actualValue: spreadPct,
            formattedExpected: "<= 10.00% vs Fair Value",
            formattedActual: fmtPct(spreadPct),
            detail: `Sale Price (${fmtCurrency(salePrice.value, sheetCurrency)}) diverges ${fmtPct(spreadPct)} from Asset Fair Value (${fmtCurrency(assetFv.value, sheetCurrency)}) — requires mandatory ${salePrice.value > assetFv.value ? "additional financing liability" : "prepaid rent ROU"} adjustment.`,
            refs: [salePrice.ref, assetFv.ref],
          });
        }
      }

      // 6B. Failed Sale-Leaseback Debt Reclassification Watch (End Obligation > 0)
      if (!hasErr("END_FAILED_SLB") && endFailed && endFailed.value > moneyTol) {
        hasFailedSlb = true;
        pushCheck({
          kind: "SLB_QUALITY_WATCH",
          accountKey: "SLB_FAILED_DEBT_WATCH",
          sheet: sheet.name,
          period,
          title: `Failed Sale-Leaseback Financing Obligation Debt Watch (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0,
          actualValue: endFailed.value,
          formattedExpected: zeroCcy,
          formattedActual: fmtCurrency(endFailed.value, sheetCurrency),
          detail: `Failed sale-leaseback financing obligation of ${fmtCurrency(endFailed.value, sheetCurrency)} remains on balance sheet — include in Total Debt for credit-agreement leverage covenants.`,
          refs: [endFailed.ref],
        });
      }

      // 6C. Non-Recurring Sale-Leaseback Gain/Loss Earnings-Quality Watch (RT49-12: covers gains, large losses & gains masking operating loss!)
      if (!hasErr("SLB_GAIN_LOSS", "OPERATING_INCOME") && slbGain && opInc && Math.abs(slbGain.value) > moneyTol) {
        if (opInc.value > moneyTol) {
          const share = Math.abs(slbGain.value) / opInc.value;
          if (share > 0.15) {
            hasTrueSlb = true;
            pushCheck({
              kind: "SLB_QUALITY_WATCH",
              accountKey: "SLB_GAIN_OPINC_QUALITY_WATCH",
              sheet: sheet.name,
              period,
              title: `Non-Recurring Sale-Leaseback ${slbGain.value > 0 ? "Gain" : "Loss"} Earnings Impact Watch (${fmtPct(share)}) (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.15,
              actualValue: share,
              formattedExpected: "<= 15.00% OpInc",
              formattedActual: fmtPct(share),
              detail: `One-time Sale-Leaseback ${slbGain.value > 0 ? "Gain" : "Loss"} (${fmtCurrency(slbGain.value, sheetCurrency)}) equals ${fmtPct(share)} of Operating Income (${fmtCurrency(opInc.value, sheetCurrency)}) — normalize recurring EBITDA/EBIT.`,
              refs: [slbGain.ref, opInc.ref],
            });
          }
        } else if (slbGain.value > moneyTol && opInc.value <= moneyTol) {
          hasTrueSlb = true;
          pushCheck({
            kind: "SLB_QUALITY_WATCH",
            accountKey: "SLB_GAIN_OPINC_QUALITY_WATCH",
            sheet: sheet.name,
            period,
            title: `Sale-Leaseback Gain Masking Operating Loss Watch (${period})`,
            status: "WARNING",
            severity: "AMBER",
            formattedExpected: "Positive recurring Operating Income",
            formattedActual: `${fmtCurrency(slbGain.value, sheetCurrency)} gain vs ${fmtCurrency(opInc.value, sheetCurrency)} OpInc`,
            detail: `One-time Sale-Leaseback Gain (${fmtCurrency(slbGain.value, sheetCurrency)}) occurred while Operating Income was ${fmtCurrency(opInc.value, sheetCurrency)} — standalone recurring operations are deeper in loss.`,
            refs: [slbGain.ref, opInc.ref],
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
      `Multiple currencies detected across sale-leaseback sheets (${Array.from(seenCurrencies).join(", ")}) — each sheet is audited in its native currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SlbAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IFRS 16.98-103"
      : hasAnyIfrs && hasAnyGaap
        ? "ASC 842-40 / IFRS 16"
        : hasNonMonetaryExchange && !hasTrueSlb && !hasFailedSlb
          ? "ASC 845"
          : "ASC 842-40 / ASC 845";

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: SlbPeriodSchedule) => T | undefined): { item: SlbPeriodSchedule; val: T } | undefined => {
    const scan = (rows: SlbPeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseSlbPeriodOrder(s.period) }))
        .filter((x): x is { s: SlbPeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseSlbPeriodOrder> } => x.val !== undefined);
      if (candidates.length === 0) return undefined;
      candidates.sort((a, b) => {
        if (a.parsed && b.parsed && a.parsed.granularity === b.parsed.granularity) return b.parsed.seq - a.parsed.seq;
        return b.idx - a.idx;
      });
      return { item: candidates[0]!.s, val: candidates[0]!.val };
    };
    return scan(primarySched) ?? scan(schedule);
  };

  const latestSale = pickLatest((s) => s.salePrice);
  const latestGain = pickLatest((s) => s.recognizedGainLoss);
  const latestFailed = pickLatest((s) => s.endFailedSlbOblig);
  const latestSpread = pickLatest((s) =>
    s.salePrice !== undefined && s.assetFairValue !== undefined && s.assetFairValue > 0
      ? Math.abs(s.salePrice - s.assetFairValue) / s.assetFairValue
      : undefined,
  );
  const latestGainOp = pickLatest((s) =>
    s.recognizedGainLoss !== undefined && s.recognizedGainLoss > 0 && s.operatingIncome !== undefined && s.operatingIncome > 0
      ? s.recognizedGainLoss / s.operatingIncome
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
      hasTrueSlb,
      hasFailedSlb,
      hasNonMonetaryExchange,
      latestSalePrice: latestSale?.val,
      latestSaleCurrency: latestSale?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestRecognizedGainLoss: latestGain?.val,
      latestEndFailedSlbOblig: latestFailed?.val,
      latestEndFailedSlbCurrency: latestFailed?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestOffMarketSpreadPct: latestSpread?.val,
      latestGainOpIncPct: latestGainOp?.val,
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

export function buildSaleLeasebackAuditMemoMarkdown(
  report: SlbAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 842-40 / IFRS 16 Sale-Leaseback & ASC 845 Non-Monetary Exchange Audit Memo");
  lines.push("");
  lines.push(`- **Client / Source:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestSalePrice !== undefined) {
    lines.push(
      `- **Sale-Leaseback Sale Price:** ${fmtCurrency(report.metrics.latestSalePrice, report.metrics.latestSaleCurrency ?? report.currency)}${report.metrics.latestOffMarketSpreadPct !== undefined ? ` (${fmtPct(report.metrics.latestOffMarketSpreadPct)} vs Fair Value)` : ""}`,
    );
  }
  if (report.metrics.latestRecognizedGainLoss !== undefined) {
    lines.push(
      `- **Recognized Gain/(Loss) on SLB:** ${fmtCurrency(report.metrics.latestRecognizedGainLoss, report.metrics.latestSaleCurrency ?? report.currency)}${report.metrics.latestGainOpIncPct !== undefined ? ` (${fmtPct(report.metrics.latestGainOpIncPct)} OpInc)` : ""}`,
    );
  }
  if (report.metrics.latestEndFailedSlbOblig !== undefined) {
    lines.push(
      `- **Ending Failed SLB Financing Obligation:** ${fmtCurrency(report.metrics.latestEndFailedSlbOblig, report.metrics.latestEndFailedSlbCurrency ?? report.currency)}`,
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 842-40 / IFRS 16 sale-leaseback & ASC 845 non-monetary exchange verifier)._`,
  );
  return lines.join("\n");
}
