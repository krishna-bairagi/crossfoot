/**
 * Crossfoot v5.6.0 — Institutional ASC 860 / IFRS 9 Accounts Receivable Factoring, Securitization
 * & ASU 2022-04 (ASC 405-50) / IAS 7 Supplier Finance Programs (Reverse Factoring) Audit Engine!
 *
 * Hardened against Round 46 Independent Staff Red-Team (`RT46-01` .. `RT46-14`):
 *  - RT46-02 & RT46-06: Textbook ASU 2022-04 ("Confirmed invoices paid during the period"), SEC 10-K & IFRS 9 labels
 *                       with strict exclusions on Beginning AP/AR, SF fees paid, DPP collections, servicing amortization,
 *                       and parenthetical unit-word stripping so `"Cash Proceeds (90% advance)"` parses cleanly!
 *  - RT46-03: Sheet-level unified sign convention for Gain/(Loss) on Sale & Factoring Fee — handles genuine Gain on Sale
 *             AND catches cross-period positive/negative sign flips!
 *  - RT46-04: `SUPP_FIN_EXCEEDS_AP` emits AMBER classification review unless sheet states obligations sit inside AP!
 *  - RT46-05: Complete domain guards (`ON_BS_ENDING_AR`, `TOTAL_AP`, `BORROWING_AVAILABILITY`, `RECOURSE_LIAB`,
 *             `SERVICING_LIAB`, `SERVICING_ASSET`, `Cash Proceeds > Sold`, `DPP > Sold`, `Proceeds+DPP > Sold`)!
 *  - RT46-10: Borrowing Base Eligible Pool Reconciliation (`Gross Pool − Ineligible − Reserves === Eligible Pool`) +
 *             FX/Dilution/Non-Cash adjustments in both ASC 860 and ASU 2022-04 rollforwards!
 *  - RT46-11..RT46-14: Dynamic IFRS 9 vs ASC 860 check titles, fixed `$k/$m/$b` scale regex, full-header banner scan,
 *             control-char stripping in `mdCell()`, and accurate core-only `periodCount`!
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

export interface SecuritizationCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type SecuritizationCheckKind =
  | "SEC_PROCEEDS_LOSS_PROOF"
  | "SEC_ROLLFORWARD_PROOF"
  | "SEC_FACILITY_CAP_PROOF"
  | "SUPP_FIN_ROLLFORWARD_PROOF"
  | "SEC_QUALITY_WATCH"
  | "SEC_EVAL_ERROR";

export interface SecuritizationAuditCheck {
  id: string;
  kind: SecuritizationCheckKind;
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
  refs: SecuritizationCellRef[];
}

export interface SecuritizationPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  receivablesSold?: number;
  cashProceeds?: number;
  deferredPurchasePrice?: number;
  recourseLiability?: number;
  servicingLiability?: number;
  servicingAsset?: number;
  factoringFee?: number;
  lossOnSale?: number;
  begFactoredAr?: number;
  collectionsRemitted?: number;
  factoredChargeOffs?: number;
  factoredDilutions?: number;
  factoredFxOther?: number;
  endFactoredAr?: number;
  onBsEndingAr?: number;
  facilityCommitment?: number;
  grossReceivablesPool?: number;
  ineligibleReceivables?: number;
  borrowingBaseReserves?: number;
  eligibleReceivables?: number;
  advanceRate?: number;
  drawnFacilityBalance?: number;
  borrowingAvailability?: number;
  begSuppFin?: number;
  suppFinConfirmed?: number;
  suppFinPaid?: number;
  suppFinFxOther?: number;
  endSuppFin?: number;
  totalAccountsPayable?: number;
  refs: SecuritizationCellRef[];
}

export interface SecuritizationMetrics {
  standardLabel: string;
  periodCount: number;
  hasFactoringSecuritization: boolean;
  hasSupplierFinance: boolean;
  hasFacilityCompliance: boolean;
  latestEndFactoredAr?: number;
  latestEndFactoredCurrency?: string;
  latestEndFactoredPeriod?: string;
  latestFactoringIntensityPct?: number;
  latestEndSuppFin?: number;
  latestEndSuppFinCurrency?: string;
  latestEndSuppFinPeriod?: string;
  latestSuppFinApPct?: number;
}

export interface SecuritizationAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: SecuritizationMetrics;
  schedule: SecuritizationPeriodSchedule[];
  checks: SecuritizationAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface SecuritizationAuditOptions {
  materiality?: number;
  currency?: string;
}

type SecKey =
  | "ADVANCE_RATE"
  | "RECEIVABLES_SOLD"
  | "CASH_PROCEEDS"
  | "DPP_HOLDBACK"
  | "RECOURSE_LIAB"
  | "SERVICING_LIAB"
  | "SERVICING_ASSET"
  | "FACTORING_FEE"
  | "LOSS_ON_SALE"
  | "BEG_FACTORED_AR"
  | "COLLECTIONS_REMITTED"
  | "FACTORED_CHARGEOFFS"
  | "SEC_DILUTIONS"
  | "SEC_FX_OTHER"
  | "END_FACTORED_AR"
  | "ON_BS_ENDING_AR"
  | "FACILITY_COMMITMENT"
  | "GROSS_RECEIVABLES_POOL"
  | "INELIGIBLE_RECEIVABLES"
  | "BORROWING_BASE_RESERVES"
  | "ELIGIBLE_RECEIVABLES"
  | "DRAWN_BALANCE"
  | "BORROWING_AVAILABILITY"
  | "BEG_SUPP_FIN"
  | "SUPP_FIN_CONFIRMED"
  | "SUPP_FIN_PAID"
  | "SUPP_FIN_FX_OTHER"
  | "END_SUPP_FIN"
  | "TOTAL_AP";

const RATE_KEYS = new Set<SecKey>(["ADVANCE_RATE"]);
const AUXILIARY_ONLY_KEYS = new Set<SecKey>(["ON_BS_ENDING_AR", "TOTAL_AP"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|€)\b|€/.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/.test(text)) return "GBP";
  if (/\b(?:JPY|¥)\b|¥/.test(text)) return "JPY";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bHKD\b|HK\$/i.test(text)) return "HKD";
  if (/\bSGD\b|S\$/i.test(text)) return "SGD";
  if (/\bNZD\b|NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|MX\$/i.test(text)) return "MXN";
  if (/\bBRL\b|R\$/i.test(text)) return "BRL";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bUSD\b|US\$|\$/.test(text)) return "USD";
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

function fmtCurrency(val: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(val);
  if (abs < 0.005) return `${sym}0.00`;
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

// RT46-12: Fix leading `\b` before `$k`/`$m`/`$b` (since `$` is non-word) so "$m", "($k)", "($b)" match reliably!
function inferScaleFromText(text: string): number {
  const lower = text.toLowerCase();
  if (/(?:\bin\s+billions\b|(?:^|[\s(])\$b(?=$|[\s)])|\(\s*\$?\s*in\s+billions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|inr|\$|€|£|₹)?\s*b(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000_000;
  }
  if (/(?:\bin\s+millions\b|(?:^|[\s(])\$m(?=$|[\s)])|\(\s*\$?\s*in\s+millions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|inr|\$|€|£|₹)?\s*m(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000;
  }
  if (
    /(?:\bin\s+(?:thousands|000s?|'000|1000s?)\b|(?:^|[\s(])\$k(?=$|[\s)])|\(\s*\$?\s*(?:in\s+)?(?:thousands?|000s?|'000|1000s?)\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|inr|\$|€|£|₹)?\s*(?:k|000s?|'000|1000s?|thousands?)\s*\))/i.test(
      lower,
    )
  ) {
    return 1_000;
  }
  return 1;
}

function cellNumericValue(cell: XlsxCellModel | undefined): number | null {
  if (!cell) return null;
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string") {
    const t = v.trim();
    if (!t || t.startsWith("=")) return null;
    const isPct = t.endsWith("%");
    const isParen = /^\(.*\)$/.test(t);
    const cleaned = t.replace(/[,$€£¥₹%\s()]/g, "");
    if (!/^[+-]?\d+(?:\.\d+)?$/.test(cleaned)) return null;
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

function normalizeRateValue(raw: number, cell: XlsxCellModel): number {
  const nf = (cell.numFmt ?? "").replace(/"[^"]*"/g, "").replace(/\\./g, "");
  const isPctFmt = nf.includes("%") || (typeof cell.cachedValue === "string" && cell.cachedValue.includes("%"));
  if (!isPctFmt && Math.abs(raw) >= 2 && Math.abs(raw) <= 100) {
    return raw / 100;
  }
  return raw;
}

function normalizeLabel(s: string): string {
  return s
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

// RT46-06: Include bare `IFRS 9` and `trade receivables derecognized` / `beneficial interest` / `secured borrowings` in context detection!
function isSecuritizationContext(text: string): boolean {
  return /\b(?:asc\s*860|asc\s*405[\s-]*50|asu\s*2022[\s-]*04|asu\s*2016[\s-]*15|ifrs\s*9(?:\.3)?|factoring|securitiz\w+|receivables?\s+(?:sold|transferred|factored|securitized|derecognized|purchase\s+facility)|supplier\s+finance|supply[\s-]*chain\s+financ\w+|reverse\s+factoring|deferred\s+purchase\s+price|beneficial\s+interest\s+in\s+sold\s+receivables?|secured\s+borrowings?\s+under\s+receivables?)\b/i.test(
    text,
  );
}

function isIfrsContext(text: string): boolean {
  return /\b(?:ifrs\s*9|ias\s*7|ifrs)\b/i.test(text);
}

function isUsGaapContext(text: string): boolean {
  return /\b(?:asc\s*860|asc\s*405[\s-]*50|asu\s*2022[\s-]*04|us\s*gaap|u\.s\.\s*gaap)\b/i.test(text);
}

function detectRowScaleMultiplier(label: string, sheetScale: number): number {
  const local = inferScaleFromText(label);
  if (local !== 1) return local;
  return sheetScale;
}

function classifySecRow(rawLabel: string, sheetHasSuppFinContext: boolean): SecKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (
    /^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|revenue|total\s+revenue|ebitda|net\s+income|gross\s+profit|headcount|days\s+sales|dso|dpo)\b/i.test(
      l,
    )
  ) {
    return null;
  }

  // RT46-06: Strip parenthetical annotations before unit-word/rate checks so `"Facility Commitment (80% advance rate)"`,
  // `"Cash Proceeds (90% advance)"`, `"Factoring Fee (2% discount)"`, `"Drawn Balance (SOFR+150bps)"` parse cleanly!
  const lNoParen = l.replace(/\([^)]*\)/g, " ").replace(/\s+/g, " ").trim();

  // 1. Advance Rate (%) — RT46-06: exclude commitment/limit/capacity rows that mention advance rate in parens!
  if (
    /\b(?:advance\s+rate|borrowing\s+base\s+advance\s+rate|securitization\s+advance\s+rate|eligibility\s+advance\s+rate)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:commitment|limit|capacity|maximum|balance|proceeds)\b/i.test(lNoParen)
  ) {
    return "ADVANCE_RATE";
  }
  if (/%|\b(?:ratio|margin|pct|percent|multiple|days|months|years|rate|yield|spread|bps|headcount|count)\b/i.test(lNoParen)) {
    return null;
  }

  // 2. Branch B: ASU 2022-04 (ASC 405-50) / IAS 7 Supplier Finance Programs (Reverse Factoring)
  const isSuppFinRow =
    /\b(?:supplier\s+finance|supply[\s-]*chain\s+financ\w+|reverse\s+factoring|confirmed\s+(?:supplier\s+)?(?:invoices?|obligations?))\b/i.test(
      lNoParen,
    );
  if (
    isSuppFinRow ||
    (sheetHasSuppFinContext &&
      /\b(?:invoices?\s+(?:confirmed|added|paid|settled)|obligations?\s+(?:confirmed|added|paid|settled)|fx\s+translation|foreign\s+currency|other\s+non[\s-]*cash)\b/i.test(
        lNoParen,
      ))
  ) {
    // RT46-06: Reject supplier finance fee/interest rows from hijacking SUPP_FIN_PAID!
    if (/\b(?:fee|fees|interest|charge|charges|expense|cost)\b/i.test(lNoParen)) return null;
    if (/\b(?:beginning|opening|start\s+of\s+period|prior\s+year\s+end)\b/i.test(lNoParen)) return "BEG_SUPP_FIN";
    if (/\b(?:ending|closing|end\s+of\s+period)\b/i.test(lNoParen)) return "END_SUPP_FIN";
    // RT46-10: Optional FX translation / other non-cash adjustment in ASU 2022-04 rollforward!
    if (/\b(?:fx|foreign\s+currency|translation|other\s+(?:non[\s-]*cash|adjustments?))\b/i.test(lNoParen)) {
      return "SUPP_FIN_FX_OTHER";
    }
    // RT46-02: Check PAID/SETTLED BEFORE CONFIRMED so `"Confirmed invoices paid during the period"` classifies as SUPP_FIN_PAID!
    if (/\b(?:paid|settled|payments?|settlements?|repaid)\b/i.test(lNoParen)) {
      return "SUPP_FIN_PAID";
    }
    if (
      /\b(?:confirmed|added|additions?|new\s+invoices?)\b/i.test(lNoParen) &&
      !/\b(?:beginning|opening|ending|closing|outstanding|balance|paid|settled|payments?|settlements?|repaid)\b/i.test(lNoParen)
    ) {
      return "SUPP_FIN_CONFIRMED";
    }
    if (/\b(?:obligations?|balance|outstanding|program\s+obligations?)\b/i.test(lNoParen)) {
      return "END_SUPP_FIN";
    }
    return null;
  }

  // RT46-06: Anchor TOTAL_AP and reject Beginning / Opening / Prior / Non-Trade / Long-Term AP!
  if (
    /^(?:total\s+|ending\s+)?(?:trade\s+)?accounts\s+payable(?:\s*,?\s*total|\s+balance)?$/i.test(lNoParen) &&
    !/\b(?:beginning|opening|prior|change\s+in|increase|decrease|non[\s-]*trade|long[\s-]*term)\b/i.test(lNoParen)
  ) {
    return "TOTAL_AP";
  }

  // 3. Branch A: ASC 860 / IFRS 9 AR Factoring, Securitization & Borrowing Base
  if (
    /\b(?:beginning|opening|start\s+of\s+period)\b/i.test(lNoParen) &&
    /\b(?:factored|securitized|transferred|sold|derecognized)\s+(?:accounts\s+|trade\s+)?receivables?\b|\b(?:factored|securitized)\s+ar\b/i.test(
      lNoParen,
    )
  ) {
    return "BEG_FACTORED_AR";
  }
  if (
    /\b(?:ending|closing|end\s+of\s+period)\b/i.test(lNoParen) &&
    /\b(?:factored|securitized|transferred|sold|derecognized)\s+(?:accounts\s+|trade\s+)?receivables?\b|\b(?:factored|securitized)\s+ar\b/i.test(
      lNoParen,
    )
  ) {
    return "END_FACTORED_AR";
  }
  if (
    /\b(?:uncollected\s+)?(?:factored|securitized|derecognized)\s+(?:accounts\s+|trade\s+)?receivables?\s+(?:outstanding|balance)\b|\btrade\s+receivables?\s+derecognized\b/i.test(
      lNoParen,
    )
  ) {
    return "END_FACTORED_AR";
  }

  // RT46-06: Support "Collections on sold receivables" in addition to "Collections remitted to factor"!
  if (
    /\b(?:collections?\s+(?:remitted|collected|transferred|on\s+(?:sold|factored|securitized)\s+receivables?)\s*(?:to\s+(?:factor|conduit|purchaser|bank))?|factor\s+collections?|securitization\s+collections?)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:deferred\s+purchase\s+price|dpp)\b/i.test(lNoParen)
  ) {
    return "COLLECTIONS_REMITTED";
  }
  if (/\b(?:factored|securitized|sold)\s+(?:receivables?\s+)?(?:charge[\s-]*offs?|write[\s-]*offs?|defaults?)\b/i.test(lNoParen)) {
    return "FACTORED_CHARGEOFFS";
  }
  // RT46-10: Dilutions / Credit Memos / Returns / Repurchases & FX Translation in ASC 860 rollforward!
  if (/\b(?:dilutions?|credit\s+memos?|sales\s+returns?|receivables?\s+repurchased|repurchases?\s+of\s+(?:sold|factored)\s+receivables?)\b/i.test(lNoParen)) {
    return "SEC_DILUTIONS";
  }
  if (
    /\b(?:factored|securitized|receivables?)\s+(?:fx|foreign\s+currency|translation|other\s+adjustments?)\b/i.test(lNoParen) ||
    (/^(?:fx|foreign\s+currency)\s+translation(?:\s+adjustments?)?$/i.test(lNoParen) && !sheetHasSuppFinContext)
  ) {
    return "SEC_FX_OTHER";
  }

  // Factoring Proceeds, DPP, Recourse, Servicing & Gain/(Loss) on Sale
  // RT46-06: Strictly reject DPP cash collections / amortization (ASU 2016-15 Investing CF!) from stealing DPP_HOLDBACK!
  if (
    /\b(?:deferred\s+purchase\s+price(?:\s+receivable)?|dpp\b|factor(?:ing)?\s+holdback|retained\s+beneficial\s+interest|beneficial\s+interest\s+(?:obtained|in\s+sold\s+receivables?))\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:collections?|collected|cash\s+received|proceeds\s+from\s+collections?|amortization)\b/i.test(lNoParen)
  ) {
    return "DPP_HOLDBACK";
  }
  if (
    /\b(?:recourse\s+(?:liability|obligation|reserve)|continuing\s+involvement\s+liability)\b/i.test(lNoParen) &&
    !/\b(?:amortization|change\s+in|beginning|opening)\b/i.test(lNoParen)
  ) {
    return "RECOURSE_LIAB";
  }
  if (
    /\bservicing\s+liability\b/i.test(lNoParen) &&
    !/\b(?:amortization|impairment|change\s+in|beginning|opening|fee)\b/i.test(lNoParen)
  ) {
    return "SERVICING_LIAB";
  }
  if (
    /\bservicing\s+asset\b/i.test(lNoParen) &&
    !/\b(?:amortization|impairment|change\s+in|beginning|opening|fee)\b/i.test(lNoParen)
  ) {
    return "SERVICING_ASSET";
  }
  // RT46-03 & RT46-06: Support Gain/(Loss), (Gain)/Loss, Gain on Sale, Loss on Derecognition of Trade Receivables!
  if (
    /\b(?:loss|gain|gain\s*\/?\s*\(?loss\)?|\(?gain\)?\s*\/?\s*loss|net\s+(?:loss|gain))\s+on\s+(?:sale|derecognition|transfer)\s+of\s+(?:accounts\s+|trade\s+)?receivables?\b|\b(?:securitization|factoring)\s+(?:loss|gain)\s+on\s+sale\b/i.test(
      l,
    )
  ) {
    return "LOSS_ON_SALE";
  }
  if (/\b(?:factoring\s+(?:fee|fees|discount|charge)|discount\s+on\s+sale\s+of\s+(?:accounts\s+|trade\s+)?receivables?|securitization\s+discount)\b/i.test(lNoParen)) {
    return "FACTORING_FEE";
  }
  if (
    /\b(?:cash\s+proceeds?\s*(?:received|from\s+(?:sale|factoring|securitization)(?:\s+of\s+(?:accounts\s+|trade\s+)?receivables?)?)?|initial\s+cash\s+proceeds?|net\s+cash\s+proceeds?\s+from\s+receivables?)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:collections?\s+of\s+deferred\s+purchase\s+price|dpp)\b/i.test(lNoParen)
  ) {
    return "CASH_PROCEEDS";
  }
  if (
    /\b(?:carrying\s+amount\s+of\s+(?:accounts\s+|trade\s+)?receivables?\s+(?:sold|transferred)|(?:gross\s+|new\s+)?(?:accounts\s+|trade\s+)?receivables?\s+(?:sold|transferred|factored|securitized)(?:\s+(?:during\s+(?:the\s+)?period|under\s+factoring\s+programs?))?|face\s+amount\s+of\s+receivables?\s+(?:sold|factored))\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:beginning|opening|ending|closing|outstanding|loss|gain|proceeds|fee|discount|collections?|beneficial\s+interest)\b/i.test(lNoParen)
  ) {
    return "RECEIVABLES_SOLD";
  }

  // Securitization / Factoring Facility Commitment, Borrowing Base Pool (Gross/Ineligible/Reserves/Eligible), Drawn Balance & Availability
  if (/\b(?:securitization|factoring|receivables?)\s+facility\s+(?:commitment|limit|capacity|maximum)\b|\bfacility\s+commitment\s+limit\b|\bfacility\s+commitment$/i.test(lNoParen)) {
    return "FACILITY_COMMITMENT";
  }
  // RT46-10: Borrowing Base Eligible Pool Reconciliation lines!
  if (/\b(?:gross\s+(?:securitization\s+)?receivables?\s+pool|total\s+receivables?\s+pool|gross\s+borrowing\s+base\s+receivables?)\b/i.test(lNoParen)) {
    return "GROSS_RECEIVABLES_POOL";
  }
  if (/\b(?:ineligible\s+(?:accounts\s+)?receivables?|concentration\s+excess|past[\s-]*due\s+ineligibles?)\b/i.test(lNoParen)) {
    return "INELIGIBLE_RECEIVABLES";
  }
  if (/\b(?:borrowing\s+base\s+reserves?|dilution\s+reserve|loss\s+reserve\s+deduction|securitization\s+reserves?)\b/i.test(lNoParen)) {
    return "BORROWING_BASE_RESERVES";
  }
  if (/\b(?:eligible\s+(?:accounts\s+)?receivables?(?:\s+pool)?|borrowing\s+base\s+eligible\s+receivables?)\b/i.test(lNoParen)) {
    return "ELIGIBLE_RECEIVABLES";
  }
  if (
    /\b(?:drawn|funded|outstanding)\s+(?:securitization|factoring|facility)\s+(?:balance|amount|borrowings?)\b|\bsecuritization\s+borrowings?\s+drawn\b|\b(?:on[\s-]*balance[\s-]*sheet\s+)?secured\s+borrowings?(?:\s+under\s+receivables?\s+facility)?\b/i.test(
      lNoParen,
    )
  ) {
    return "DRAWN_BALANCE";
  }
  if (/\b(?:borrowing\s+base\s+availability|available\s+(?:securitization|factoring)\s+capacity|unused\s+(?:securitization|factoring)\s+availability)\b/i.test(lNoParen)) {
    return "BORROWING_AVAILABILITY";
  }

  // On-Balance-Sheet Ending AR (RT46-06: strictly exclude Beginning/Opening/Change-in AR, and support "Trade receivables, net"!)
  if (
    /\b(?:on[\s-]*balance[\s-]*sheet\s+(?:accounts\s+receivable|trade\s+receivables?|ar)|ending\s+(?:on[\s-]*balance[\s-]*sheet\s+)?(?:net\s+)?(?:accounts|trade)\s+receivables?|(?:accounts|trade)\s+receivables?\s*,?\s*net(?:\s+on\s+balance\s+sheet)?)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:beginning|opening|prior|change\s+in|factored|securitized|sold|transferred|eligible|ineligible|derecognized)\b/i.test(
      lNoParen,
    )
  ) {
    return "ON_BS_ENDING_AR";
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: SecuritizationCellRef;
}

function findHeaderRowAndPeriods(sheet: XlsxSheetModel): {
  headerRow: number;
  periodCols: Array<{ col: number; label: string }>;
  labelCol: number;
} | null {
  let bestRow = -1;
  let bestCols: Array<{ col: number; label: string }> = [];
  let bestLabelCol = 0;

  for (let r = 0; r < Math.min(sheet.rowCount, 25); r++) {
    const periods: Array<{ col: number; label: string }> = [];
    let firstTextCol = -1;
    for (let c = 0; c < Math.min(sheet.colCount, 64); c++) {
      const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
      if (!cell) continue;
      const txt = String(cell.evaluatedValue ?? cell.cachedValue ?? "").trim();
      if (!txt) continue;
      if (firstTextCol === -1) firstTextCol = c;
      if (c > 0 && (parsePureTemporalPeriod(txt) !== null || /^(?:FY|Q[1-4]|H[12]|YTD|LTM|20\d{2}|19\d{2})\b/i.test(txt))) {
        periods.push({ col: c, label: txt });
      }
    }
    if (periods.length > bestCols.length) {
      bestRow = r;
      bestCols = periods;
      bestLabelCol = firstTextCol >= 0 && firstTextCol < periods[0]!.col ? firstTextCol : 0;
    }
  }

  if (bestRow >= 0 && bestCols.length > 0) {
    return { headerRow: bestRow, periodCols: bestCols, labelCol: bestLabelCol };
  }
  return null;
}

function colIdxToLetters(idx: number): string {
  let n = idx + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function emptyReport(sourceName: string, currency: string, warnings: string[]): SecuritizationAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 860 / ASC 405-50",
      periodCount: 0,
      hasFactoringSecuritization: false,
      hasSupplierFinance: false,
      hasFacilityCompliance: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runSecuritizationAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: SecuritizationAuditOptions,
): SecuritizationAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const wb = input.xlsxModel;
  const fallbackCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, fallbackCurrency, warnings);
  }

  const wbTitleText = wb.sheets.map((s) => s.name).join(" ");
  const wbCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(wbTitleText) ?? "USD";
  const safeMat = opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;

  const checks: SecuritizationAuditCheck[] = [];
  const schedule: SecuritizationPeriodSchedule[] = [];
  const seenCurrencies = new Set<string>();
  let primaryCurrency: string | undefined;
  let primarySheetName: string | undefined;
  let hasAnyIfrs = false;
  let hasAnyGaap = false;
  let hasFactoringSecuritization = false;
  let hasSupplierFinance = false;
  let hasFacilityCompliance = false;
  let anySheetMatched = false;

  const pushCheck = (c: Omit<SecuritizationAuditCheck, "id">) => {
    checks.push({ id: `SEC-${checks.length + 1}`, ...c });
  };

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    // RT46-12: Scan banner text up to headerRow across columns 0..12 so banners below row 5 are never missed!
    const bannerParts: string[] = [sheet.name];
    for (let r = 0; r <= Math.min(sheet.rowCount - 1, Math.max(4, headerInfo.headerRow)); r++) {
      for (let c = 0; c < Math.min(sheet.colCount, 12); c++) {
        const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
        if (!cell) continue;
        const v = cell.evaluatedValue ?? cell.cachedValue;
        if (typeof v === "string" && v.trim()) bannerParts.push(v.trim());
      }
    }
    const bannerText = bannerParts.join(" ");
    const sheetContext = isSecuritizationContext(bannerText);
    const sheetHasSuppFinContext = /\b(?:supplier\s+finance|supply[\s-]*chain\s+financ\w+|reverse\s+factoring|asu\s*2022[\s-]*04|asc\s*405[\s-]*50)\b/i.test(
      bannerText,
    );
    // RT46-04: Detect whether sheet explicitly states confirmed supplier finance obligations are included inside Accounts Payable!
    const sheetSuppFinInsideAp =
      /\b(?:included\s+in\s+accounts\s+payable|classified\s+within\s+accounts\s+payable|presented\s+in\s+accounts\s+payable|within\s+accounts\s+payable)\b/i.test(
        bannerText,
      );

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

    const matchedRows: Array<{ row: number; label: string; key: SecKey }> = [];
    const distinctKeys = new Set<SecKey>();
    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      if (!lblCell) continue;
      const lbl = String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim();
      if (!lbl) continue;
      const key = classifySecRow(lbl, sheetHasSuppFinContext);
      if (key) {
        matchedRows.push({ row: r, label: lbl, key });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("RECEIVABLES_SOLD") ||
      distinctKeys.has("BEG_FACTORED_AR") ||
      distinctKeys.has("END_FACTORED_AR") ||
      distinctKeys.has("DRAWN_BALANCE") ||
      distinctKeys.has("BEG_SUPP_FIN") ||
      distinctKeys.has("END_SUPP_FIN") ||
      distinctKeys.has("SUPP_FIN_CONFIRMED");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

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
    const secStdTag = sheetIfrs && !sheetGaap ? "IFRS 9" : "ASC 860";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * sheetScale, 1);
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    // Pre-extract all period maps so we can infer one sheet-level Gain/(Loss) & Factoring Fee sign convention (RT46-03)!
    const periodSnapshots: Array<{ period: string; m: Map<SecKey, ExtractedCell>; errKeys: Set<SecKey> }> = [];
    for (const pc of periodCols) {
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<SecKey, ExtractedCell>();
      const errKeys = new Set<SecKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "SEC_EVAL_ERROR",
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
        if (m.has(mr.key)) {
          warnings.push(`Sheet "${sheet.name}" (${period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        let val = rawNum;
        if (RATE_KEYS.has(mr.key)) {
          val = normalizeRateValue(rawNum, cell);
        } else {
          val = rawNum * detectRowScaleMultiplier(mr.label, sheetScale);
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

    // RT46-03: Infer unified sheet-level sign convention for LOSS_ON_SALE & FACTORING_FEE across ALL periods!
    // Gain/(Loss) polarity: label starts with "Gain" (e.g. "Gain/(Loss) on Sale", "Gain on Sale", "Net Gain/(Loss)") -> gain is +, loss is - (multiplier = -1 against expLossPos)!
    // Otherwise check whether non-zero reported values across periods consistently use negative expense polarity (multiplier = -1) vs positive loss polarity (multiplier = +1).
    let lossPolarity: 1 | -1 = 1;
    let lossHasPos = false;
    let lossHasNeg = false;
    let lossLabelGainFirst = false;
    for (const snap of periodSnapshots) {
      const los = snap.m.get("LOSS_ON_SALE");
      const rs = snap.m.get("RECEIVABLES_SOLD");
      const cp = snap.m.get("CASH_PROCEEDS");
      if (!los) continue;
      if (/^(?:net\s+)?gain(?:\s*\/\s*\(?loss\)?|\s+on\s+)/i.test(los.label.trim())) {
        lossLabelGainFirst = true;
      }
      if (rs && cp) {
        const expLossPos =
          rs.value -
          cp.value -
          (snap.m.get("DPP_HOLDBACK")?.value ?? 0) +
          (snap.m.get("RECOURSE_LIAB")?.value ?? 0) +
          (snap.m.get("SERVICING_LIAB")?.value ?? 0) -
          (snap.m.get("SERVICING_ASSET")?.value ?? 0);
        if (expLossPos > moneyTol) {
          if (los.value > moneyTol) lossHasPos = true;
          else if (los.value < -moneyTol) lossHasNeg = true;
        }
      }
    }
    if (lossLabelGainFirst) {
      lossPolarity = -1; // Gain is +, Loss is -
    } else if (lossHasNeg && !lossHasPos) {
      lossPolarity = -1; // Consistently reported as negative P&L expense
    } else {
      lossPolarity = 1; // Standard positive Loss on Sale (if mixed signs across periods, the flipped period will FAIL!)
    }

    let feePolarity: 1 | -1 = 1;
    let feeHasPos = false;
    let feeHasNeg = false;
    for (const snap of periodSnapshots) {
      const ff = snap.m.get("FACTORING_FEE");
      const rs = snap.m.get("RECEIVABLES_SOLD");
      const cp = snap.m.get("CASH_PROCEEDS");
      if (!ff || !rs || !cp) continue;
      const expFeePos = rs.value - cp.value - (snap.m.get("DPP_HOLDBACK")?.value ?? 0);
      if (expFeePos > moneyTol) {
        if (ff.value > moneyTol) feeHasPos = true;
        else if (ff.value < -moneyTol) feeHasNeg = true;
      }
    }
    if (feeHasNeg && !feeHasPos) feePolarity = -1;

    let prevFactored: { period: string; val: number; ref: SecuritizationCellRef; seq?: number; gran?: string } | null = null;
    let prevSuppFin: { period: string; val: number; ref: SecuritizationCellRef; seq?: number; gran?: string } | null = null;

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: SecKey[]) => keys.some((k) => errKeys.has(k));

      // RT46-14: Only record schedule period when at least one core factoring/securitization/supplier-finance key is present!
      const hasCoreFieldInPeriod = Array.from(m.keys()).some((k) => !AUXILIARY_ONLY_KEYS.has(k));

      const recSold = m.get("RECEIVABLES_SOLD");
      const cashProc = m.get("CASH_PROCEEDS");
      const dpp = m.get("DPP_HOLDBACK");
      const recLiab = m.get("RECOURSE_LIAB");
      const servLiab = m.get("SERVICING_LIAB");
      const servAsset = m.get("SERVICING_ASSET");
      const factFee = m.get("FACTORING_FEE");
      const lossOnSale = m.get("LOSS_ON_SALE");
      const begFact = m.get("BEG_FACTORED_AR");
      const collRem = m.get("COLLECTIONS_REMITTED");
      const chargeOff = m.get("FACTORED_CHARGEOFFS");
      const dilutions = m.get("SEC_DILUTIONS");
      const secFxOther = m.get("SEC_FX_OTHER");
      const endFact = m.get("END_FACTORED_AR");
      const onBsAr = m.get("ON_BS_ENDING_AR");
      const facComm = m.get("FACILITY_COMMITMENT");
      const grossPool = m.get("GROSS_RECEIVABLES_POOL");
      const ineligRec = m.get("INELIGIBLE_RECEIVABLES");
      const bbReserves = m.get("BORROWING_BASE_RESERVES");
      const eligRec = m.get("ELIGIBLE_RECEIVABLES");
      const advRate = m.get("ADVANCE_RATE");
      const drawn = m.get("DRAWN_BALANCE");
      const avail = m.get("BORROWING_AVAILABILITY");
      const begSf = m.get("BEG_SUPP_FIN");
      const sfConf = m.get("SUPP_FIN_CONFIRMED");
      const sfPaid = m.get("SUPP_FIN_PAID");
      const sfFxOther = m.get("SUPP_FIN_FX_OTHER");
      const endSf = m.get("END_SUPP_FIN");
      const totAp = m.get("TOTAL_AP");

      if (hasCoreFieldInPeriod) {
        schedule.push({
          sheet: sheet.name,
          currency: sheetCurrency,
          period,
          periodIndex: schedule.length,
          receivablesSold: recSold?.value,
          cashProceeds: cashProc?.value,
          deferredPurchasePrice: dpp?.value,
          recourseLiability: recLiab?.value,
          servicingLiability: servLiab?.value,
          servicingAsset: servAsset?.value,
          factoringFee: factFee?.value,
          lossOnSale: lossOnSale?.value,
          begFactoredAr: begFact?.value,
          collectionsRemitted: collRem?.value,
          factoredChargeOffs: chargeOff?.value,
          factoredDilutions: dilutions?.value,
          factoredFxOther: secFxOther?.value,
          endFactoredAr: endFact?.value,
          onBsEndingAr: onBsAr?.value,
          facilityCommitment: facComm?.value,
          grossReceivablesPool: grossPool?.value,
          ineligibleReceivables: ineligRec?.value,
          borrowingBaseReserves: bbReserves?.value,
          eligibleReceivables: eligRec?.value,
          advanceRate: advRate?.value,
          drawnFacilityBalance: drawn?.value,
          borrowingAvailability: avail?.value,
          begSuppFin: begSf?.value,
          suppFinConfirmed: sfConf?.value,
          suppFinPaid: sfPaid?.value,
          suppFinFxOther: sfFxOther?.value,
          endSuppFin: endSf?.value,
          totalAccountsPayable: totAp?.value,
          refs: Array.from(m.values()).map((v) => v.ref),
        });
      }

      // ── Domain-Bound Guards (RT46-05: complete non-negativity across all balance-sheet assets/liabilities!) ──
      const checkNonNeg = (cell: ExtractedCell | undefined, key: SecKey, kind: SecuritizationCheckKind, name: string) => {
        if (!hasErr(key) && cell && cell.value < -moneyTol) {
          if (kind === "SEC_PROCEEDS_LOSS_PROOF" || kind === "SEC_ROLLFORWARD_PROOF") hasFactoringSecuritization = true;
          else if (kind === "SEC_FACILITY_CAP_PROOF") hasFacilityCompliance = true;
          else if (kind === "SUPP_FIN_ROLLFORWARD_PROOF") hasSupplierFinance = true;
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

      checkNonNeg(recSold, "RECEIVABLES_SOLD", "SEC_PROCEEDS_LOSS_PROOF", "Receivables Sold / Transferred");
      checkNonNeg(cashProc, "CASH_PROCEEDS", "SEC_PROCEEDS_LOSS_PROOF", "Cash Proceeds Received");
      checkNonNeg(dpp, "DPP_HOLDBACK", "SEC_PROCEEDS_LOSS_PROOF", "Deferred Purchase Price (DPP)");
      checkNonNeg(recLiab, "RECOURSE_LIAB", "SEC_PROCEEDS_LOSS_PROOF", "Recourse Liability");
      checkNonNeg(servLiab, "SERVICING_LIAB", "SEC_PROCEEDS_LOSS_PROOF", "Servicing Liability");
      checkNonNeg(servAsset, "SERVICING_ASSET", "SEC_PROCEEDS_LOSS_PROOF", "Servicing Asset");
      checkNonNeg(begFact, "BEG_FACTORED_AR", "SEC_ROLLFORWARD_PROOF", "Beginning Factored Receivables");
      checkNonNeg(endFact, "END_FACTORED_AR", "SEC_ROLLFORWARD_PROOF", "Ending Factored Receivables");
      checkNonNeg(onBsAr, "ON_BS_ENDING_AR", "SEC_ROLLFORWARD_PROOF", "On-Balance-Sheet Accounts Receivable");
      checkNonNeg(facComm, "FACILITY_COMMITMENT", "SEC_FACILITY_CAP_PROOF", "Facility Commitment Limit");
      checkNonNeg(grossPool, "GROSS_RECEIVABLES_POOL", "SEC_FACILITY_CAP_PROOF", "Gross Receivables Pool");
      checkNonNeg(eligRec, "ELIGIBLE_RECEIVABLES", "SEC_FACILITY_CAP_PROOF", "Eligible Receivables Pool");
      checkNonNeg(drawn, "DRAWN_BALANCE", "SEC_FACILITY_CAP_PROOF", "Drawn Securitization Balance");
      checkNonNeg(avail, "BORROWING_AVAILABILITY", "SEC_FACILITY_CAP_PROOF", "Borrowing Base Availability");
      checkNonNeg(begSf, "BEG_SUPP_FIN", "SUPP_FIN_ROLLFORWARD_PROOF", "Beginning Supplier Finance Obligations");
      checkNonNeg(sfConf, "SUPP_FIN_CONFIRMED", "SUPP_FIN_ROLLFORWARD_PROOF", "Supplier Finance Invoices Confirmed");
      checkNonNeg(endSf, "END_SUPP_FIN", "SUPP_FIN_ROLLFORWARD_PROOF", "Ending Supplier Finance Obligations");
      checkNonNeg(totAp, "TOTAL_AP", "SUPP_FIN_ROLLFORWARD_PROOF", "Total Accounts Payable");

      if (!hasErr("ADVANCE_RATE") && advRate && (advRate.value <= 0 || advRate.value > 1 + 1e-9)) {
        hasFacilityCompliance = true;
        pushCheck({
          kind: "SEC_FACILITY_CAP_PROOF",
          accountKey: "ADVANCE_RATE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Out-of-Range Securitization Advance Rate (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "(0.00%, 100.00%]",
          formattedActual: fmtPct(advRate.value),
          detail: `Securitization Advance Rate (${fmtPct(advRate.value)}) must lie in (0%, 100%].`,
          refs: [advRate.ref],
        });
      }

      // RT46-05: Proceeds & DPP sanity bounds against Carrying Amount of Receivables Sold!
      const hasDisclosedGain =
        lossOnSale !== undefined && lossPolarity * lossOnSale.value < -moneyTol;
      if (!hasErr("RECEIVABLES_SOLD", "CASH_PROCEEDS") && recSold && cashProc && recSold.value >= 0 && cashProc.value > recSold.value + moneyTol && !hasDisclosedGain) {
        hasFactoringSecuritization = true;
        pushCheck({
          kind: "SEC_PROCEEDS_LOSS_PROOF",
          accountKey: "SEC_PROCEEDS_EXCEEDS_SOLD",
          sheet: sheet.name,
          period,
          title: `Cash Proceeds Exceed Carrying Amount of Receivables Sold (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: recSold.value,
          actualValue: cashProc.value,
          formattedExpected: `<= ${fmtCurrency(recSold.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(cashProc.value, sheetCurrency),
          detail: `Cash Proceeds (${fmtCurrency(cashProc.value, sheetCurrency)}) exceed Carrying Amount of Receivables Sold (${fmtCurrency(recSold.value, sheetCurrency)}) without a disclosed servicing asset / premium.`,
          refs: [cashProc.ref, recSold.ref],
        });
      }
      if (!hasErr("RECEIVABLES_SOLD", "DPP_HOLDBACK") && recSold && dpp && recSold.value >= 0 && dpp.value > recSold.value + moneyTol) {
        hasFactoringSecuritization = true;
        pushCheck({
          kind: "SEC_PROCEEDS_LOSS_PROOF",
          accountKey: "SEC_DPP_EXCEEDS_SOLD",
          sheet: sheet.name,
          period,
          title: `Deferred Purchase Price Exceeds Receivables Sold (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: recSold.value,
          actualValue: dpp.value,
          formattedExpected: `<= ${fmtCurrency(recSold.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(dpp.value, sheetCurrency),
          detail: `Deferred Purchase Price (${fmtCurrency(dpp.value, sheetCurrency)}) exceeds Receivables Sold (${fmtCurrency(recSold.value, sheetCurrency)}).`,
          refs: [dpp.ref, recSold.ref],
        });
      }

      // ── CHECK 1A: ASC 860-20-40-1B / IFRS 9.3.2 Factoring Proceeds & Gain/(Loss)-on-Sale Proof (RT46-03 & RT46-11!) ──
      if (
        !hasErr("RECEIVABLES_SOLD", "CASH_PROCEEDS", "DPP_HOLDBACK", "RECOURSE_LIAB", "SERVICING_LIAB", "SERVICING_ASSET", "LOSS_ON_SALE") &&
        recSold &&
        cashProc &&
        lossOnSale &&
        recSold.value >= 0 &&
        cashProc.value >= 0 &&
        (dpp === undefined || dpp.value >= 0) &&
        (recLiab === undefined || recLiab.value >= 0) &&
        (servLiab === undefined || servLiab.value >= 0) &&
        (servAsset === undefined || servAsset.value >= 0)
      ) {
        hasFactoringSecuritization = true;
        const expLossPos =
          recSold.value -
          cashProc.value -
          (dpp?.value ?? 0) +
          (recLiab?.value ?? 0) +
          (servLiab?.value ?? 0) -
          (servAsset?.value ?? 0);
        const expSigned = lossPolarity * expLossPos;
        const diff = Math.abs(lossOnSale.value - expSigned);
        const ok = diff <= moneyTol;
        const isGain = expLossPos < -moneyTol;
        pushCheck({
          kind: "SEC_PROCEEDS_LOSS_PROOF",
          accountKey: "SEC_LOSS_ON_SALE",
          sheet: sheet.name,
          period,
          title: ok
            ? `${secStdTag} ${isGain ? "Gain" : "Loss"}-on-Sale of Receivables Proof (${period})`
            : `${secStdTag} ${isGain ? "Gain" : "Loss"}-on-Sale of Receivables Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expSigned,
          actualValue: lossOnSale.value,
          formattedExpected: fmtCurrency(expSigned, sheetCurrency),
          formattedActual: fmtCurrency(lossOnSale.value, sheetCurrency),
          detail: ok
            ? `Carrying Sold (${fmtCurrency(recSold.value, sheetCurrency)}) − Cash Proceeds (${fmtCurrency(cashProc.value, sheetCurrency)})${dpp ? ` − DPP (${fmtCurrency(dpp.value, sheetCurrency)})` : ""}${recLiab ? ` + Recourse (${fmtCurrency(recLiab.value, sheetCurrency)})` : ""}${servAsset ? ` − Servicing Asset (${fmtCurrency(servAsset.value, sheetCurrency)})` : ""} ties to ${isGain ? "Gain" : "Loss"} on Sale (${fmtCurrency(lossOnSale.value, sheetCurrency)}).`
            : `Expected ${isGain ? "Gain" : "Loss"} on Sale ${fmtCurrency(expSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(lossOnSale.value, sheetCurrency)}.`,
          refs: [recSold.ref, cashProc.ref, dpp?.ref, recLiab?.ref, servLiab?.ref, servAsset?.ref, lossOnSale.ref].filter(
            (x): x is SecuritizationCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 1B: Factoring Fee / Discount Proof (RT46-03 & RT46-05: sheet-level polarity + reject negative gross fee!) ──
      if (
        !hasErr("RECEIVABLES_SOLD", "CASH_PROCEEDS", "DPP_HOLDBACK", "FACTORING_FEE") &&
        recSold &&
        cashProc &&
        factFee &&
        recSold.value >= 0 &&
        cashProc.value >= 0 &&
        (dpp === undefined || dpp.value >= 0)
      ) {
        hasFactoringSecuritization = true;
        const expFeePos = recSold.value - cashProc.value - (dpp?.value ?? 0);
        if (expFeePos < -moneyTol) {
          pushCheck({
            kind: "SEC_PROCEEDS_LOSS_PROOF",
            accountKey: "SEC_FACTORING_FEE_DOMAIN",
            sheet: sheet.name,
            period,
            title: `Cash Proceeds + DPP Exceed Receivables Sold (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: recSold.value,
            actualValue: cashProc.value + (dpp?.value ?? 0),
            formattedExpected: `<= ${fmtCurrency(recSold.value, sheetCurrency)}`,
            formattedActual: fmtCurrency(cashProc.value + (dpp?.value ?? 0), sheetCurrency),
            detail: `Cash Proceeds + DPP (${fmtCurrency(cashProc.value + (dpp?.value ?? 0), sheetCurrency)}) exceed Receivables Sold (${fmtCurrency(recSold.value, sheetCurrency)}), implying an invalid negative factoring fee (${fmtCurrency(expFeePos, sheetCurrency)}).`,
            refs: [recSold.ref, cashProc.ref, dpp?.ref, factFee.ref].filter((x): x is SecuritizationCellRef => Boolean(x)),
          });
        } else {
          const expFee = feePolarity * expFeePos;
          const diff = Math.abs(factFee.value - expFee);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "SEC_PROCEEDS_LOSS_PROOF",
            accountKey: "SEC_FACTORING_FEE",
            sheet: sheet.name,
            period,
            title: ok ? `Factoring Proceeds & Discount Fee Proof (${period})` : `Factoring Proceeds & Discount Fee Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expFee,
            actualValue: factFee.value,
            formattedExpected: fmtCurrency(expFee, sheetCurrency),
            formattedActual: fmtCurrency(factFee.value, sheetCurrency),
            detail: ok
              ? `Receivables Sold (${fmtCurrency(recSold.value, sheetCurrency)}) − Cash Proceeds (${fmtCurrency(cashProc.value, sheetCurrency)})${dpp ? ` − DPP (${fmtCurrency(dpp.value, sheetCurrency)})` : ""} ties to Factoring Fee (${fmtCurrency(factFee.value, sheetCurrency)}).`
              : `Expected Factoring Fee / Discount ${fmtCurrency(expFee, sheetCurrency)}, but schedule reports ${fmtCurrency(factFee.value, sheetCurrency)}.`,
            refs: [recSold.ref, cashProc.ref, dpp?.ref, factFee.ref].filter((x): x is SecuritizationCellRef => Boolean(x)),
          });
        }
      }

      // ── CHECK 2: Factored / Securitized Receivables Rollforward (RT46-10: supports Dilutions/Returns & FX Translation!) ──
      if (
        !hasErr("BEG_FACTORED_AR", "RECEIVABLES_SOLD", "COLLECTIONS_REMITTED", "FACTORED_CHARGEOFFS", "SEC_DILUTIONS", "SEC_FX_OTHER", "END_FACTORED_AR") &&
        begFact &&
        endFact &&
        begFact.value >= 0 &&
        endFact.value >= 0 &&
        (recSold || collRem || chargeOff || dilutions || secFxOther)
      ) {
        hasFactoringSecuritization = true;
        const expEndFact =
          begFact.value +
          (recSold?.value ?? 0) -
          Math.abs(collRem?.value ?? 0) -
          Math.abs(chargeOff?.value ?? 0) -
          Math.abs(dilutions?.value ?? 0) +
          (secFxOther?.value ?? 0);
        const diff = Math.abs(endFact.value - expEndFact);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SEC_ROLLFORWARD_PROOF",
          accountKey: "SEC_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `Factored / Securitized Receivables Rollforward Proof (${period})` : `Factored / Securitized Receivables Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndFact,
          actualValue: endFact.value,
          formattedExpected: fmtCurrency(expEndFact, sheetCurrency),
          formattedActual: fmtCurrency(endFact.value, sheetCurrency),
          detail: ok
            ? `Beg Factored AR (${fmtCurrency(begFact.value, sheetCurrency)}) + Sold (${fmtCurrency(recSold?.value ?? 0, sheetCurrency)}) − Collections (${fmtCurrency(Math.abs(collRem?.value ?? 0), sheetCurrency)})${chargeOff ? ` − Charge-Offs (${fmtCurrency(Math.abs(chargeOff.value), sheetCurrency)})` : ""}${dilutions ? ` − Dilutions (${fmtCurrency(Math.abs(dilutions.value), sheetCurrency)})` : ""}${secFxOther ? ` + FX/Other (${fmtCurrency(secFxOther.value, sheetCurrency)})` : ""} ties to End Factored AR (${fmtCurrency(endFact.value, sheetCurrency)}).`
            : `Expected Ending Factored Receivables ${fmtCurrency(expEndFact, sheetCurrency)}, but schedule reports ${fmtCurrency(endFact.value, sheetCurrency)}.`,
          refs: [begFact.ref, recSold?.ref, collRem?.ref, chargeOff?.ref, dilutions?.ref, secFxOther?.ref, endFact.ref].filter(
            (x): x is SecuritizationCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 3A (RT46-10): Borrowing Base Eligible Receivables Pool Reconciliation (`Gross − Ineligible − Reserves === Eligible`) ──
      if (
        !hasErr("GROSS_RECEIVABLES_POOL", "INELIGIBLE_RECEIVABLES", "BORROWING_BASE_RESERVES", "ELIGIBLE_RECEIVABLES") &&
        grossPool &&
        eligRec &&
        grossPool.value >= 0 &&
        eligRec.value >= 0 &&
        (ineligRec || bbReserves)
      ) {
        hasFacilityCompliance = true;
        const expElig =
          grossPool.value - Math.abs(ineligRec?.value ?? 0) - Math.abs(bbReserves?.value ?? 0);
        const diff = Math.abs(eligRec.value - expElig);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SEC_FACILITY_CAP_PROOF",
          accountKey: "SEC_ELIGIBLE_POOL_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Securitization Eligible Receivables Pool Proof (${period})` : `Securitization Eligible Receivables Pool Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expElig,
          actualValue: eligRec.value,
          formattedExpected: fmtCurrency(expElig, sheetCurrency),
          formattedActual: fmtCurrency(eligRec.value, sheetCurrency),
          detail: ok
            ? `Gross Pool (${fmtCurrency(grossPool.value, sheetCurrency)})${ineligRec ? ` − Ineligibles (${fmtCurrency(Math.abs(ineligRec.value), sheetCurrency)})` : ""}${bbReserves ? ` − Reserves (${fmtCurrency(Math.abs(bbReserves.value), sheetCurrency)})` : ""} ties to Eligible Receivables (${fmtCurrency(eligRec.value, sheetCurrency)}).`
            : `Expected Eligible Receivables Pool ${fmtCurrency(expElig, sheetCurrency)}, but schedule reports ${fmtCurrency(eligRec.value, sheetCurrency)}.`,
          refs: [grossPool.ref, ineligRec?.ref, bbReserves?.ref, eligRec.ref].filter((x): x is SecuritizationCellRef => Boolean(x)),
        });
      }

      // ── CHECK 3B: Securitization Facility Commitment Cap, Borrowing Base Cap & Availability Proof ──
      if (!hasErr("FACILITY_COMMITMENT", "DRAWN_BALANCE") && facComm && drawn && facComm.value >= 0 && drawn.value >= 0) {
        hasFacilityCompliance = true;
        const ok = drawn.value <= facComm.value + moneyTol;
        pushCheck({
          kind: "SEC_FACILITY_CAP_PROOF",
          accountKey: "SEC_COMMITMENT_CAP",
          sheet: sheet.name,
          period,
          title: ok ? `Securitization Facility Commitment Cap Proof (${period})` : `Securitization Facility Over-Commitment Breach (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: facComm.value,
          actualValue: drawn.value,
          formattedExpected: `<= ${fmtCurrency(facComm.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(drawn.value, sheetCurrency),
          detail: ok
            ? `Drawn Securitization Balance (${fmtCurrency(drawn.value, sheetCurrency)}) is within Facility Commitment Limit (${fmtCurrency(facComm.value, sheetCurrency)}).`
            : `Drawn Balance (${fmtCurrency(drawn.value, sheetCurrency)}) exceeds Facility Commitment Limit (${fmtCurrency(facComm.value, sheetCurrency)}).`,
          refs: [drawn.ref, facComm.ref],
        });
      }

      let borrowingBaseLimit: number | undefined;
      if (
        !hasErr("ELIGIBLE_RECEIVABLES", "ADVANCE_RATE", "DRAWN_BALANCE") &&
        eligRec &&
        advRate &&
        drawn &&
        eligRec.value >= 0 &&
        advRate.value > 0 &&
        advRate.value <= 1 &&
        drawn.value >= 0
      ) {
        hasFacilityCompliance = true;
        borrowingBaseLimit = eligRec.value * advRate.value;
        const ok = drawn.value <= borrowingBaseLimit + moneyTol;
        pushCheck({
          kind: "SEC_FACILITY_CAP_PROOF",
          accountKey: "SEC_BORROWING_BASE_CAP",
          sheet: sheet.name,
          period,
          title: ok ? `Securitization Borrowing Base Cap Proof (${period})` : `Securitization Borrowing Base Over-Advance Breach (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: borrowingBaseLimit,
          actualValue: drawn.value,
          formattedExpected: `<= ${fmtCurrency(borrowingBaseLimit, sheetCurrency)}`,
          formattedActual: fmtCurrency(drawn.value, sheetCurrency),
          detail: ok
            ? `Drawn Balance (${fmtCurrency(drawn.value, sheetCurrency)}) is within Borrowing Base (${fmtCurrency(eligRec.value, sheetCurrency)} × ${fmtPct(advRate.value)} = ${fmtCurrency(borrowingBaseLimit, sheetCurrency)}).`
            : `Drawn Balance (${fmtCurrency(drawn.value, sheetCurrency)}) exceeds Eligible Borrowing Base (${fmtCurrency(borrowingBaseLimit, sheetCurrency)}) — mandatory paydown required.`,
          refs: [drawn.ref, eligRec.ref, advRate.ref],
        });
      }

      if (
        !hasErr("FACILITY_COMMITMENT", "ELIGIBLE_RECEIVABLES", "ADVANCE_RATE", "DRAWN_BALANCE", "BORROWING_AVAILABILITY") &&
        avail &&
        avail.value >= 0 &&
        drawn &&
        drawn.value >= 0 &&
        (facComm || borrowingBaseLimit !== undefined)
      ) {
        hasFacilityCompliance = true;
        const effectiveCap =
          facComm && borrowingBaseLimit !== undefined
            ? Math.min(facComm.value, borrowingBaseLimit)
            : (borrowingBaseLimit ?? facComm!.value);
        const expAvail = Math.max(0, effectiveCap - drawn.value);
        const diff = Math.abs(avail.value - expAvail);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SEC_FACILITY_CAP_PROOF",
          accountKey: "SEC_AVAILABILITY_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Securitization Borrowing Availability Proof (${period})` : `Securitization Borrowing Availability Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAvail,
          actualValue: avail.value,
          formattedExpected: fmtCurrency(expAvail, sheetCurrency),
          formattedActual: fmtCurrency(avail.value, sheetCurrency),
          detail: ok
            ? `Effective Capacity (${fmtCurrency(effectiveCap, sheetCurrency)}) − Drawn (${fmtCurrency(drawn.value, sheetCurrency)}) ties to Reported Availability (${fmtCurrency(avail.value, sheetCurrency)}).`
            : `Expected Borrowing Availability ${fmtCurrency(expAvail, sheetCurrency)}, but schedule reports ${fmtCurrency(avail.value, sheetCurrency)}.`,
          refs: [facComm?.ref, eligRec?.ref, advRate?.ref, drawn.ref, avail.ref].filter(
            (x): x is SecuritizationCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 4: ASU 2022-04 (ASC 405-50-50-3) / IAS 7 Mandatory Supplier Finance Obligations Rollforward (RT46-10: FX/Other!) ──
      if (
        !hasErr("BEG_SUPP_FIN", "SUPP_FIN_CONFIRMED", "SUPP_FIN_PAID", "SUPP_FIN_FX_OTHER", "END_SUPP_FIN") &&
        begSf &&
        endSf &&
        begSf.value >= 0 &&
        endSf.value >= 0 &&
        (sfConf || sfPaid || sfFxOther)
      ) {
        hasSupplierFinance = true;
        const expEndSf = begSf.value + (sfConf?.value ?? 0) - Math.abs(sfPaid?.value ?? 0) + (sfFxOther?.value ?? 0);
        const diff = Math.abs(endSf.value - expEndSf);
        const ok = diff <= moneyTol;
        const stdTag = sheetIfrs && !sheetGaap ? "IAS 7" : "ASU 2022-04";
        pushCheck({
          kind: "SUPP_FIN_ROLLFORWARD_PROOF",
          accountKey: "SUPP_FIN_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Supplier Finance Obligations Rollforward Proof (${period})` : `${stdTag} Supplier Finance Obligations Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndSf,
          actualValue: endSf.value,
          formattedExpected: fmtCurrency(expEndSf, sheetCurrency),
          formattedActual: fmtCurrency(endSf.value, sheetCurrency),
          detail: ok
            ? `Beg Confirmed Obligations (${fmtCurrency(begSf.value, sheetCurrency)}) + Confirmed (${fmtCurrency(sfConf?.value ?? 0, sheetCurrency)}) − Paid (${fmtCurrency(Math.abs(sfPaid?.value ?? 0), sheetCurrency)})${sfFxOther ? ` + FX/Other (${fmtCurrency(sfFxOther.value, sheetCurrency)})` : ""} ties to End Obligations (${fmtCurrency(endSf.value, sheetCurrency)}).`
            : `Expected Ending Supplier Finance Obligations ${fmtCurrency(expEndSf, sheetCurrency)}, but schedule reports ${fmtCurrency(endSf.value, sheetCurrency)}.`,
          refs: [begSf.ref, sfConf?.ref, sfPaid?.ref, sfFxOther?.ref, endSf.ref].filter((x): x is SecuritizationCellRef => Boolean(x)),
        });
      }

      // ── CHECK 5: Consecutive-Period Opening Carryforward Proofs ──
      const curParsed = parsePureTemporalPeriod(period);
      const isConsec = (prev: { seq?: number; gran?: string } | null): boolean =>
        Boolean(prev && prev.seq !== undefined && curParsed !== null && prev.gran === curParsed.granularity && curParsed.seq === prev.seq + 1);

      if (prevFactored && begFact && !hasErr("BEG_FACTORED_AR") && isConsec(prevFactored)) {
        hasFactoringSecuritization = true;
        const diff = Math.abs(begFact.value - prevFactored.val);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SEC_ROLLFORWARD_PROOF",
          accountKey: "SEC_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok
            ? `Factored Receivables Carryforward Proof (${prevFactored.period} -> ${period})`
            : `Factored Receivables Carryforward Break (${prevFactored.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevFactored.val,
          actualValue: begFact.value,
          formattedExpected: fmtCurrency(prevFactored.val, sheetCurrency),
          formattedActual: fmtCurrency(begFact.value, sheetCurrency),
          detail: ok
            ? `Beginning Factored Receivables (${fmtCurrency(begFact.value, sheetCurrency)}) ties to prior Ending balance (${prevFactored.period}).`
            : `Beginning Factored Receivables (${fmtCurrency(begFact.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevFactored.val, sheetCurrency)}).`,
          refs: [prevFactored.ref, begFact.ref],
        });
      }
      if (prevSuppFin && begSf && !hasErr("BEG_SUPP_FIN") && isConsec(prevSuppFin)) {
        hasSupplierFinance = true;
        const diff = Math.abs(begSf.value - prevSuppFin.val);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SUPP_FIN_ROLLFORWARD_PROOF",
          accountKey: "SUPP_FIN_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok
            ? `Supplier Finance Carryforward Proof (${prevSuppFin.period} -> ${period})`
            : `Supplier Finance Carryforward Break (${prevSuppFin.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevSuppFin.val,
          actualValue: begSf.value,
          formattedExpected: fmtCurrency(prevSuppFin.val, sheetCurrency),
          formattedActual: fmtCurrency(begSf.value, sheetCurrency),
          detail: ok
            ? `Beginning Supplier Finance Obligations (${fmtCurrency(begSf.value, sheetCurrency)}) ties to prior Ending balance (${prevSuppFin.period}).`
            : `Beginning Supplier Finance Obligations (${fmtCurrency(begSf.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevSuppFin.val, sheetCurrency)}).`,
          refs: [prevSuppFin.ref, begSf.ref],
        });
      }

      prevFactored = endFact && !hasErr("END_FACTORED_AR") ? { period, val: endFact.value, ref: endFact.ref, seq: curParsed?.seq, gran: curParsed?.granularity } : null;
      prevSuppFin = endSf && !hasErr("END_SUPP_FIN") ? { period, val: endSf.value, ref: endSf.ref, seq: curParsed?.seq, gran: curParsed?.granularity } : null;

      // ── CHECK 6: Institutional QofE, True-Sale Derecognition & Credit Rating Watches (AMBER) ──
      if (!hasErr("END_FACTORED_AR", "ON_BS_ENDING_AR") && endFact && onBsAr && endFact.value > moneyTol && onBsAr.value >= 0) {
        const managedAr = onBsAr.value + endFact.value;
        if (managedAr > moneyTol) {
          const intensity = endFact.value / managedAr;
          if (intensity > 0.25) {
            hasFactoringSecuritization = true;
            pushCheck({
              kind: "SEC_QUALITY_WATCH",
              accountKey: "SEC_FACTORING_INTENSITY_WATCH",
              sheet: sheet.name,
              period,
              title: `High Off-Balance-Sheet AR Factoring Intensity Watch (${fmtPct(intensity)}) (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.25,
              actualValue: intensity,
              formattedExpected: "<= 25.00%",
              formattedActual: fmtPct(intensity),
              detail: `Off-balance-sheet Factored Receivables (${fmtCurrency(endFact.value, sheetCurrency)}) represent ${fmtPct(intensity)} of Total Managed AR (${fmtCurrency(managedAr, sheetCurrency)}) — adjust DSO, Working Capital, and Operating Cash Flow (ASU 2016-15) for factoring pull-forward.`,
              refs: [endFact.ref, onBsAr.ref],
            });
          }
        }
      }

      if (!hasErr("RECOURSE_LIAB", "RECEIVABLES_SOLD") && recLiab && recLiab.value > moneyTol && recSold && recSold.value > moneyTol) {
        const recRatio = recLiab.value / recSold.value;
        if (recRatio > 0.10) {
          hasFactoringSecuritization = true;
          pushCheck({
            kind: "SEC_QUALITY_WATCH",
            accountKey: "SEC_RECOURSE_DERECOGNITION_WATCH",
            sheet: sheet.name,
            period,
            title: `High Recourse / True-Sale Derecognition Risk Watch (${fmtPct(recRatio)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.10,
            actualValue: recRatio,
            formattedExpected: "<= 10.00%",
            formattedActual: fmtPct(recRatio),
            detail: `Recourse Liability (${fmtCurrency(recLiab.value, sheetCurrency)}) is ${fmtPct(recRatio)} of Receivables Transferred (${fmtCurrency(recSold.value, sheetCurrency)}) — evaluate ASC 860-10-40-5 / IFRS 9.3.2.6 substantial-risks-and-rewards transfer vs. secured borrowing.`,
            refs: [recLiab.ref, recSold.ref],
          });
        }
      }

      // RT46-04: Supplier Finance vs Accounts Payable — emit WARNING (AMBER) when SF > AP unless sheet explicitly classifies SF inside AP!
      if (!hasErr("END_SUPP_FIN", "TOTAL_AP") && endSf && totAp && totAp.value > moneyTol && endSf.value >= 0) {
        const sfRatio = endSf.value / totAp.value;
        if (endSf.value > totAp.value + moneyTol) {
          hasSupplierFinance = true;
          pushCheck({
            kind: sheetSuppFinInsideAp ? "SUPP_FIN_ROLLFORWARD_PROOF" : "SEC_QUALITY_WATCH",
            accountKey: "SUPP_FIN_EXCEEDS_AP",
            sheet: sheet.name,
            period,
            title: sheetSuppFinInsideAp
              ? `Supplier Finance Obligations Exceed Total Accounts Payable (${period})`
              : `Supplier Finance Classification Review (Exceeds Trade AP) (${period})`,
            status: sheetSuppFinInsideAp ? "FAIL" : "WARNING",
            severity: sheetSuppFinInsideAp ? "RED" : "AMBER",
            expectedValue: totAp.value,
            actualValue: endSf.value,
            formattedExpected: `<= ${fmtCurrency(totAp.value, sheetCurrency)}`,
            formattedActual: fmtCurrency(endSf.value, sheetCurrency),
            detail: sheetSuppFinInsideAp
              ? `Ending Supplier Finance Obligations (${fmtCurrency(endSf.value, sheetCurrency)}) exceed Total Accounts Payable (${fmtCurrency(totAp.value, sheetCurrency)}) despite being classified within AP.`
              : `Ending Supplier Finance Obligations (${fmtCurrency(endSf.value, sheetCurrency)}) exceed Trade Accounts Payable (${fmtCurrency(totAp.value, sheetCurrency)}) — verify balance-sheet presentation (Accrued Expenses / Other Current Liabilities / Short-Term Debt per ASC 405-50-50-3(a) / IAS 7.44H).`,
            refs: [endSf.ref, totAp.ref],
          });
        } else if (sfRatio > 0.25) {
          hasSupplierFinance = true;
          pushCheck({
            kind: "SEC_QUALITY_WATCH",
            accountKey: "SUPP_FIN_CONCENTRATION_WATCH",
            sheet: sheet.name,
            period,
            title: `High Supplier Finance AP Concentration Watch (${fmtPct(sfRatio)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.25,
            actualValue: sfRatio,
            formattedExpected: "<= 25.00%",
            formattedActual: fmtPct(sfRatio),
            detail: `Supplier Finance Obligations (${fmtCurrency(endSf.value, sheetCurrency)}) represent ${fmtPct(sfRatio)} of Total Accounts Payable (${fmtCurrency(totAp.value, sheetCurrency)}) — review extended payment terms for debt-like reclassification risk (ASU 2022-04 / credit-agency debt adjustment).`,
            refs: [endSf.ref, totAp.ref],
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
      `Multiple currencies detected across factoring / securitization / supplier finance schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IFRS 9 / IAS 7"
      : (hasFactoringSecuritization || hasFacilityCompliance) && hasSupplierFinance
        ? "ASC 860 / ASC 405-50"
        : hasSupplierFinance
          ? "ASC 405-50 (ASU 2022-04)"
          : "ASC 860";

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SecuritizationAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedSched = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    return a.periodIndex - b.periodIndex;
  });
  const primaryRev = [...sortedSched.filter((s) => s.sheet === primarySheetName)].reverse();
  const allRev = [...sortedSched].reverse();
  const pick = <T,>(fn: (s: SecuritizationPeriodSchedule) => T | undefined): { item: SecuritizationPeriodSchedule; val: T } | undefined => {
    for (const s of primaryRev) {
      const v = fn(s);
      if (v !== undefined) return { item: s, val: v };
    }
    for (const s of allRev) {
      const v = fn(s);
      if (v !== undefined) return { item: s, val: v };
    }
    return undefined;
  };

  const latestFact = pick((s) => (s.endFactoredAr !== undefined && s.endFactoredAr >= 0 ? s.endFactoredAr : undefined));
  const latestFactInt = pick((s) =>
    s.endFactoredAr !== undefined && s.endFactoredAr >= 0 && s.onBsEndingAr !== undefined && s.onBsEndingAr >= 0 && s.endFactoredAr + s.onBsEndingAr > 0
      ? s.endFactoredAr / (s.endFactoredAr + s.onBsEndingAr)
      : undefined,
  );
  const latestSf = pick((s) => (s.endSuppFin !== undefined && s.endSuppFin >= 0 ? s.endSuppFin : undefined));
  const latestSfPct = pick((s) =>
    s.endSuppFin !== undefined &&
    s.endSuppFin >= 0 &&
    s.totalAccountsPayable !== undefined &&
    s.totalAccountsPayable > 0 &&
    s.endSuppFin <= s.totalAccountsPayable
      ? s.endSuppFin / s.totalAccountsPayable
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
      hasFactoringSecuritization,
      hasSupplierFinance,
      hasFacilityCompliance,
      latestEndFactoredAr: latestFact?.val,
      latestEndFactoredCurrency: latestFact?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEndFactoredPeriod: latestFact?.item.period,
      latestFactoringIntensityPct: latestFactInt?.val,
      latestEndSuppFin: latestSf?.val,
      latestEndSuppFinCurrency: latestSf?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEndSuppFinPeriod: latestSf?.item.period,
      latestSuppFinApPct: latestSfPct?.val,
    },
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

// RT46-13: Strip C0/C1 control chars directly inside mdCell() for all SDK callers!
function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
    .replace(/\|/g, "\\|");
}

export function buildSecuritizationAuditMemoMarkdown(
  report: SecuritizationAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 860 / IFRS 9 AR Factoring, Securitization & ASU 2022-04 Supplier Finance Audit Memo");
  lines.push("");
  lines.push(`- **Client / Source:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestEndFactoredAr !== undefined) {
    lines.push(
      `- **Ending Factored / Securitized Receivables:** ${fmtCurrency(report.metrics.latestEndFactoredAr, report.metrics.latestEndFactoredCurrency ?? report.currency)}${report.metrics.latestEndFactoredPeriod ? ` (${mdCell(report.metrics.latestEndFactoredPeriod)})` : ""}`,
    );
  }
  if (report.metrics.latestFactoringIntensityPct !== undefined) {
    lines.push(`- **Off-BS AR Factoring Intensity:** ${fmtPct(report.metrics.latestFactoringIntensityPct)}`);
  }
  if (report.metrics.latestEndSuppFin !== undefined) {
    lines.push(
      `- **Ending Supplier Finance Obligations (ASU 2022-04):** ${fmtCurrency(report.metrics.latestEndSuppFin, report.metrics.latestEndSuppFinCurrency ?? report.currency)}${report.metrics.latestEndSuppFinPeriod ? ` (${mdCell(report.metrics.latestEndSuppFinPeriod)})` : ""}`,
    );
  }
  if (report.metrics.latestSuppFinApPct !== undefined) {
    lines.push(`- **Supplier Finance % of Total AP:** ${fmtPct(report.metrics.latestSuppFinApPct)}`);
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 860 / IFRS 9 & ASU 2022-04 factoring, securitization & supplier finance verifier)._`,
  );
  return lines.join("\n");
}
