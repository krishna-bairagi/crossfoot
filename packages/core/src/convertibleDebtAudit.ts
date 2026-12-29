/**
 * Crossfoot v5.3.0 — Institutional ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt,
 * If-Converted Diluted EPS (Mandatory ASU 2020-06 If-Converted Method & Anti-Dilution Guard),
 * IAS 32 Liability/Equity Bifurcation, Capped Call / Bond Hedge + Warrant Overlay
 * & Induced Conversion Expense Audit Engine!
 *
 * Audits SIX deterministic ASC 470-20 / ASU 2020-06 / IAS 32 institutional proofs:
 *  1. `CONV_CONVERSION_TERMS_PROOF`:
 *     - Conversion Ratio (shares per $1,000 par) === 1,000 / Conversion Price
 *     - Total Conversion Shares === Principal Face Value / Conversion Price
 *     - Conversion Value (Parity) === Conversion Shares × Current Stock Price
 *     - Conversion Premium % === (Conversion Price − Reference Stock Price) / Reference Stock Price
 *  2. `CONV_IF_CONVERTED_EPS_PROOF` (ASU 2020-06 / ASC 260-10-45-40):
 *     - After-Tax Interest Add-Back === Pre-Tax Convertible Interest × (1 − Tax Rate)
 *     - Anti-Dilution Guard (ASC 260-10-45-17): Incremental EPS = After-Tax Interest / Conversion Shares vs Basic EPS
 *       (catches anti-dilutive convertibles improperly included in Diluted EPS or under Net Loss!)
 *     - Adjusted Diluted Net Income & Adjusted Diluted Shares & If-Converted Diluted EPS === Adj NI / Adj Shares
 *  3. `CONV_IAS32_BIFURCATION_PROOF` (IAS 32 / Legacy Split Accounting):
 *     - Principal / Gross Proceeds === Liability Component + Equity Conversion Option Component
 *     - Net Carrying Value === Liability Component (or Principal − Unamortized Discount) − Unamortized DIC
 *  4. `CONV_CAPPED_CALL_AND_INDUCED_PROOF`:
 *     - Bond Hedge Cost − Warrant Proceeds === Net Call Spread Cost
 *     - Capped Call Anti-Dilution Share Offset at Current Stock Price (capped at Cap Price)
 *     - ASC 470-20-40-16 Induced Conversion Expense === Total Consideration FV − Original Terms Securities FV
 *  5. `CONV_MONEYNESS_WATCH`:
 *     - In-the-Money / Parity >= Par Watch (Stock Price >= Conversion Price)
 *     - Material Dilution Overhang Watch (Conversion Shares / Basic Shares > 10%)
 *  6. `CONV_EVAL_ERROR`: Full Excel formula error detection on any convertible debt cell.
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export type ConvertibleCheckKind =
  | "CONV_CONVERSION_TERMS_PROOF"
  | "CONV_IF_CONVERTED_EPS_PROOF"
  | "CONV_IAS32_BIFURCATION_PROOF"
  | "CONV_CAPPED_CALL_AND_INDUCED_PROOF"
  | "CONV_MONEYNESS_WATCH"
  | "CONV_EVAL_ERROR";

export interface ConvertibleCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface ConvertibleAuditCheck {
  id: string;
  kind: ConvertibleCheckKind;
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
  refs: ConvertibleCellRef[];
}

export interface ConvertiblePeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  principalFace?: number;
  conversionPrice?: number;
  conversionRatio?: number;
  conversionShares?: number;
  currentStockPrice?: number;
  referenceStockPrice?: number;
  conversionValue?: number;
  conversionPremiumPct?: number;
  preTaxConvInterest?: number;
  taxRate?: number;
  afterTaxIntAddBack?: number;
  netIncomeCommon?: number;
  adjDilutedNetIncome?: number;
  basicShares?: number;
  otherDilutiveShares?: number;
  adjDilutedShares?: number;
  basicEps?: number;
  dilutedEps?: number;
  incrementalEps?: number;
  liabilityComponent?: number;
  equityComponent?: number;
  unamortizedDiscount?: number;
  unamortizedDic?: number;
  netCarryingValue?: number;
  cappedCallCapPrice?: number;
  cappedCallOffsetShares?: number;
  bondHedgeCost?: number;
  warrantProceeds?: number;
  netCallSpreadCost?: number;
  inducedTotalFv?: number;
  inducedOrigFv?: number;
  inducedConvExpense?: number;
  refs: ConvertibleCellRef[];
}

export interface ConvertibleAuditMetrics {
  standardLabel: string;
  periodCount: number;
  hasConversionTerms: boolean;
  hasIfConvertedEps: boolean;
  hasIas32Bifurcation: boolean;
  hasCappedCallOrInduced: boolean;
  latestPrincipalFace?: number;
  latestPrincipalCurrency?: string;
  latestConversionPrice?: number;
  latestConversionPriceCurrency?: string;
  latestConversionShares?: number;
  latestDilutedEps?: number;
  latestDilutedEpsCurrency?: string;
}

export interface ConvertibleDebtAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: ConvertibleAuditMetrics;
  schedule: ConvertiblePeriodSnapshot[];
  checks: ConvertibleAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface ConvertibleDebtAuditOptions {
  materiality?: number;
}

type ConvKey =
  | "PRINCIPAL"
  | "CONV_PRICE"
  | "CONV_RATIO"
  | "CONV_SHARES"
  | "STOCK_PRICE"
  | "REF_STOCK_PRICE"
  | "CONV_VALUE"
  | "CONV_PREMIUM_PCT"
  | "CONV_INT_PRETAX"
  | "TAX_RATE"
  | "AFTER_TAX_INT"
  | "NI_COMMON"
  | "ADJ_DILUTED_NI"
  | "BASIC_SHARES"
  | "OTHER_DILUTIVE_SHARES"
  | "ADJ_DILUTED_SHARES"
  | "BASIC_EPS"
  | "DILUTED_EPS"
  | "INCREMENTAL_EPS"
  | "LIABILITY_COMP"
  | "EQUITY_COMP"
  | "UNAMORT_DISCOUNT"
  | "UNAMORT_DIC"
  | "NET_CARRYING_VALUE"
  | "CAPPED_CALL_CAP"
  | "CAPPED_CALL_OFFSET"
  | "BOND_HEDGE_COST"
  | "WARRANT_PROCEEDS"
  | "NET_CALL_SPREAD_COST"
  | "INDUCED_TOTAL_FV"
  | "INDUCED_ORIG_FV"
  | "INDUCED_CONV_EXPENSE";

const UNSCALED_KEYS = new Set<ConvKey>([
  "CONV_PRICE",
  "CONV_RATIO",
  "STOCK_PRICE",
  "REF_STOCK_PRICE",
  "CONV_PREMIUM_PCT",
  "TAX_RATE",
  "BASIC_EPS",
  "DILUTED_EPS",
  "INCREMENTAL_EPS",
  "CAPPED_CALL_CAP",
]);

const SHARE_KEYS = new Set<ConvKey>([
  "CONV_SHARES",
  "BASIC_SHARES",
  "OTHER_DILUTIVE_SHARES",
  "ADJ_DILUTED_SHARES",
  "CAPPED_CALL_OFFSET",
]);

const PERCENT_KEYS = new Set<ConvKey>(["CONV_PREMIUM_PCT", "TAX_RATE"]);

const EXCEL_ERROR_RE =
  /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!|GETTING_DATA|BLOCKED!|CONNECT!|UNKNOWN!|FIELD!)$/i;

function detectCurrency(text: string): string | null {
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
  if (/\bUSD\b|US\$|\$/.test(text)) return "USD";
  return null;
}

function currencySymbol(ccy: string): string {
  switch (ccy) {
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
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
    default:
      return "$";
  }
}

function fmtCurrency(val: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtPerShare(val: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const sign = val < 0 ? "-" : "";
  return `${sign}${sym}${Math.abs(val).toFixed(2)}`;
}

function fmtShares(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B shs`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M shs`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(2)}K shs`;
  return `${sign}${abs.toFixed(4)} shs`;
}

function fmtPct(val: number): string {
  return `${(val * 100).toFixed(2)}%`;
}

function detectUnitScaleFromText(text: string): number {
  const lower = text.toLowerCase();
  if (/(?:\bin\s+billions\b|\$b\b|\(\s*\$?\s*in\s+billions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*b(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000_000;
  }
  if (/(?:\bin\s+millions\b|\$m\b|\(\s*\$?\s*in\s+millions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*m(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000;
  }
  if (
    /(?:\bin\s+(?:thousands|000s?|'000|1000s?)\b|\$k\b|\(\s*\$?\s*(?:in\s+)?(?:thousands?|000s?|'000|1000s?)\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*(?:k|000s?|'000|1000s?|thousands?)\s*\))/i.test(
      lower,
    )
  ) {
    return 1_000;
  }
  return 1;
}

function detectShareScaleFromText(
  text: string,
  fallbackScale: number,
  isRowLabel = false,
): { scale: number; explicit: boolean } {
  const lower = text.toLowerCase();
  // RT43-01: Support billions, millions, thousands, and explicit exact/whole shares!
  if (/\b(?:exact|whole|actual|unscaled)\s+shares?\b|\bshares?\s+in\s+(?:exact|whole|ones|units)\b/i.test(lower)) {
    return { scale: 1, explicit: true };
  }
  if (/\bshares?\s+in\s+billions\b|\(\s*(?:in\s+)?billions?\s+of\s+shares?\s*\)|\(\s*shs?\s+in\s+billions?\s*\)/i.test(lower)) {
    return { scale: 1_000_000_000, explicit: true };
  }
  if (/\bshares?\s+in\s+millions\b|\(\s*(?:in\s+)?millions?\s+of\s+shares?\s*\)|\(\s*shs?\s+in\s+millions?\s*\)/i.test(lower)) {
    return { scale: 1_000_000, explicit: true };
  }
  if (/\bshares?\s+in\s+thousands\b|\(\s*(?:in\s+)?thousands?\s+of\s+shares?\s*\)|\(\s*shs?\s+in\s+thousands?\s*\)/i.test(lower)) {
    return { scale: 1_000, explicit: true };
  }
  if (isRowLabel) {
    const rowSc = detectUnitScaleFromText(text);
    if (rowSc !== 1) return { scale: rowSc, explicit: true };
  }
  return { scale: fallbackScale, explicit: false };
}

function parseParDenominationFromRatioLabel(label: string): { parBase: number; parUnit: string } {
  // RT43-08: Parse explicit par base like "per €100,000", "per $1,000", "per $1" instead of hardcoding $1,000!
  const m = label.match(/\bper\s+([\$€£¥]|CHF\s*|USD\s*|EUR\s*|GBP\s*)?(\d{1,3}(?:,\d{3})+|\d+)(k)?\b/i);
  if (m) {
    const rawNum = Number(m[2]!.replace(/,/g, ""));
    const mult = m[3] ? 1000 : 1;
    const parBase = rawNum * mult;
    if (Number.isFinite(parBase) && parBase > 0) {
      const sym = (m[1] ?? "$").trim();
      const unitStr = parBase >= 1000 && parBase % 1000 === 0 ? `${sym}${parBase / 1000}K` : `${sym}${parBase}`;
      return { parBase, parUnit: unitStr };
    }
  }
  return { parBase: 1000, parUnit: "$1K" };
}

function isPercentFormatCode(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function getNumericFromCell(cell: XlsxCellModel): number | null {
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  return "";
}

function getCellErrorString(cell: XlsxCellModel): string | null {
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

function colIndexToLetters(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

function isLikelyColumnHeader(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 52) return false;
  if (parsePureTemporalPeriod(t) !== null) return true;
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4]\s*['’-]?\d{2,4}|[1-4]q\s*\d{2,4}|ytd|ltm|current\s+period|prior\s+period)$/i.test(t)) {
    return true;
  }
  if (
    /\b(?:20\d{2}\s+notes?|notes?\s+due\s+(?:20\d{2}|19\d{2})|\d+(?:\.\d+)?%\s+(?:convertible\s+|senior\s+)?notes?|convertible\s+notes?|tranche\s+[a-z0-9]+|series\s+[a-z0-9]+|senior\s+notes?)\b/i.test(
      t,
    )
  ) {
    return true;
  }
  return false;
}

function detectLabelColumn(grid: Map<string, XlsxCellModel>, maxRow: number): number {
  let col1 = 0;
  let col2 = 0;
  const startR = maxRow >= 4 ? 3 : 1;
  for (let r = startR; r <= Math.min(maxRow, 50); r++) {
    if (grid.get(`${r}:1`) && getStringFromCell(grid.get(`${r}:1`)!)) col1 += 1;
    if (grid.get(`${r}:2`) && getStringFromCell(grid.get(`${r}:2`)!)) col2 += 1;
  }
  return col1 === 0 && col2 >= 2 ? 2 : 1;
}

function classifyConvLabel(label: string): ConvKey | null {
  const l = label.toLowerCase().trim();
  if (!l) return null;

  // 1. Rate / Percentage lines FIRST
  if (/\b(?:conversion\s+premium|initial\s+conversion\s+premium)\b/i.test(l)) return "CONV_PREMIUM_PCT";
  if (/\b(?:statutory\s+|marginal\s+|effective\s+)?(?:income\s+)?tax\s+rate\b/i.test(l)) return "TAX_RATE";
  // RT43-06: Strip inline coupon prefixes like "0.00% Convertible Senior Notes due 2028 Principal" or "1.5% Interest expense..." before rate exclusion!
  const lNoCoupon = l.replace(/\b\d+(?:\.\d+)?%\s+(?=(?:convertible|senior|subordinated|notes?|debentures?|bonds?|interest)\b)/gi, "").trim();
  if (/%|\b(?:coupon\s+rate|interest\s+rate|yield|margin|pct|percent)\b/i.test(lNoCoupon)) return null;

  // 2. EPS lines
  if (/\bincremental\s+(?:if[\s-]*converted\s+)?eps\b|\beps\s+impact\s+of\s+convertible\b/i.test(l)) {
    return "INCREMENTAL_EPS";
  }
  if (/\bbasic\s+(?:eps|earnings\s+per\s+share|loss\s+per\s+share)\b/i.test(l) && !/\b(?:continuing|discontinued)\b/i.test(l)) {
    return "BASIC_EPS";
  }
  if (/\b(?:if[\s-]*converted\s+)?diluted\s+(?:eps|earnings\s+per\s+share|loss\s+per\s+share)\b/i.test(l) && !/\b(?:continuing|discontinued)\b/i.test(l)) {
    return "DILUTED_EPS";
  }

  // 3. Induced Conversion Expense (ASC 470-20-40-16)
  if (/\b(?:fair\s+value\s+of\s+)?(?:total\s+)?consideration\s+(?:transferred|paid|issued)\b/i.test(l)) {
    return "INDUCED_TOTAL_FV";
  }
  if (/\b(?:fair\s+value\s+of\s+)?(?:securities|shares)\s+issuable\s+under\s+original\s+terms\b|\boriginal\s+terms\s+(?:securities\s+)?fair\s+value\b/i.test(l)) {
    return "INDUCED_ORIG_FV";
  }
  if (/\binduced\s+conversion\s+(?:expense|charge|loss)\b/i.test(l)) {
    return "INDUCED_CONV_EXPENSE";
  }

  // 4. Capped Call / Bond Hedge + Warrant Overlay
  if (/\b(?:capped\s+call\s+)?cap\s+price\b|\bupper\s+strike\s+price\b/i.test(l)) return "CAPPED_CALL_CAP";
  if (/\b(?:capped\s+call|call\s+spread)\s+(?:anti[\s-]*dilution\s+)?(?:share\s+)?offset\b|\bshares?\s+(?:delivered|offset)\s+(?:by|under)\s+capped\s+call\b/i.test(l)) {
    return "CAPPED_CALL_OFFSET";
  }
  if (/\b(?:convertible\s+note\s+|bond\s+)hedge\s+(?:cost|premium|purchase)\b/i.test(l)) return "BOND_HEDGE_COST";
  if (/\bwarrant\s+(?:sale\s+)?proceeds\b|\bproceeds\s+from\s+(?:sale\s+of\s+)?warrants?\b/i.test(l)) {
    return "WARRANT_PROCEEDS";
  }
  if (/\bnet\s+(?:call\s+spread|bond\s+hedge|capped\s+call)\s+cost\b/i.test(l)) return "NET_CALL_SPREAD_COST";

  // 5. Conversion Terms & Parity
  if (/\b(?:effective\s+)?conversion\s+price\b|\b(?:initial\s+)?strike\s+price\b/i.test(l)) return "CONV_PRICE";
  if (/\bconversion\s+rate\b|\bconversion\s+ratio\b|\bshares?\s+per\s+\$?1,?000\b/i.test(l)) return "CONV_RATIO";
  if (/\b(?:reference|issuance|initial)\s+(?:stock|share)\s+price\b/i.test(l)) return "REF_STOCK_PRICE";
  if (/\b(?:current|market|closing|period[\s-]*end|average)\s+(?:stock|share)\s+price\b|^stock\s+price$/i.test(l)) {
    return "STOCK_PRICE";
  }
  if (/\b(?:conversion\s+value|parity\s+value|if[\s-]*converted\s+value)\b/i.test(l)) return "CONV_VALUE";
  if (
    /\b(?:total\s+)?(?:if[\s-]*converted\s+)?conversion\s+shares?\b|\bshares?\s+issuable\s+upon\s+conversion\b|\bconvertible\s+(?:debt\s+)?(?:dilutive\s+)?shares?\b/i.test(
      l,
    )
  ) {
    return "CONV_SHARES";
  }

  // 6. If-Converted Diluted EPS Numerator & Denominator (ASU 2020-06)
  if (/\bafter[\s-]*tax\s+(?:convertible\s+)?interest(?:\s+expense)?\s*(?:add[\s-]*back)?\b|\binterest\s+add[\s-]*back\s*\(net\s+of\s+tax\)|\bconvertible\s+interest\s+add[\s-]*back\b/i.test(l)) {
    return "AFTER_TAX_INT";
  }
  if (/\b(?:pre[\s-]*tax\s+)?convertible\s+(?:debt\s+|note\s+)?interest(?:\s+expense)?\b|\binterest\s+expense\s+on\s+convertible\b/i.test(l)) {
    return "CONV_INT_PRETAX";
  }
  if (/\b(?:adjusted|if[\s-]*converted|diluted)\s+net\s+(?:income|earnings|loss)(?:\s+for\s+diluted\s+eps)?\b|\bnumerator\s+for\s+diluted\s+eps\b/i.test(l)) {
    return "ADJ_DILUTED_NI";
  }
  // RT43-07: Support "Net income (loss) attributable to common stockholders" & "Weighted-average diluted shares"!
  if (
    /\bnet\s+(?:income|earnings|loss)(?:\s*\/?\s*\((?:loss|income)\))?\s+(?:available|attributable)\s+to\s+common\b|^(?:basic\s+)?net\s+(?:income|earnings|loss)(?:\s*\/?\s*\((?:loss|income)\))?$/i.test(
      l,
    )
  ) {
    return "NI_COMMON";
  }
  if (/\bother\s+dilutive\s+(?:securities|shares|options|rsus?)\b/i.test(l)) return "OTHER_DILUTIVE_SHARES";
  if (
    /\b(?:adjusted|if[\s-]*converted|total)\s+diluted\s+(?:weighted[\s-]*average\s+)?shares?\b|\bdiluted\s+weighted[\s-]*average\s+shares?\b|\bweighted[\s-]*average\s+(?:adjusted\s+|if[\s-]*converted\s+)?diluted\s+(?:common\s+)?shares?\b|\bweighted[\s-]*average\s+shares?\s+used\s+in\s+(?:computing\s+)?diluted\s+eps\b/i.test(
      l,
    )
  ) {
    return "ADJ_DILUTED_SHARES";
  }
  if (/\bbasic\s+(?:weighted[\s-]*average\s+)?(?:common\s+)?shares?\b|\bweighted[\s-]*average\s+basic\s+(?:common\s+)?shares?\b/i.test(l)) {
    return "BASIC_SHARES";
  }

  // 7. IAS 32 Bifurcation & Carrying Value
  if (/\bliability\s+component(?:\s+(?:fair\s+value|at\s+issuance|carrying\s+amount))?\b/i.test(l)) return "LIABILITY_COMP";
  if (/\bequity\s+(?:conversion\s+option\s+)?component\b|\bconversion\s+option\s+(?:in\s+equity|component)\b/i.test(l)) {
    return "EQUITY_COMP";
  }
  if (/\bunamortized\s+(?:debt\s+)?discount\b/i.test(l)) return "UNAMORT_DISCOUNT";
  if (/\bunamortized\s+(?:debt\s+)?issuance\s+costs?\b|\bunamortized\s+dic\b/i.test(l)) return "UNAMORT_DIC";
  if (/\b(?:net\s+)?carrying\s+(?:value|amount)(?:\s+of\s+convertible\s+(?:debt|notes?))?\b|\bconvertible\s+(?:senior\s+)?(?:notes?|debt),?\s+net\b/i.test(l)) {
    return "NET_CARRYING_VALUE";
  }
  if (
    /\b(?:aggregate\s+)?principal(?:\s+(?:face\s+)?(?:value|amount))?(?:\s+of\s+convertible\s+(?:notes?|debt))?\b|\bconvertible\s+(?:senior\s+)?(?:notes?|debt)\s+principal\b|\bgross\s+convertible\s+proceeds\b/i.test(
      l,
    )
  ) {
    return "PRINCIPAL";
  }

  return null;
}

export function runConvertibleDebtAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: ConvertibleDebtAuditOptions = {},
): ConvertibleDebtAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): ConvertibleDebtAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 470-20 / ASU 2020-06 / IAS 32",
      periodCount: 0,
      hasConversionTerms: false,
      hasIfConvertedEps: false,
      hasIas32Bifurcation: false,
      hasCappedCallOrInduced: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  });

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) {
    return emptyReport(
      "USD",
      input.pdfModel
        ? ["ASC 470-20 / ASU 2020-06 Convertible Debt & If-Converted EPS audit requires an Excel, CSV, or TSV workbook."]
        : [],
    );
  }

  let wbBanner = "";
  for (const sh of wb.sheets) {
    if (/^_Crossfoot_/i.test(sh.name)) continue;
    wbBanner += sh.name + " ";
    for (const c of sh.cells.values()) {
      if (c.row <= 4) {
        const s = getStringFromCell(c);
        if (s) wbBanner += s + " ";
      }
    }
  }
  const wbCurrency = detectCurrency(wbBanner) ?? "USD";
  const wbScale = detectUnitScaleFromText(wbBanner);

  const checks: ConvertibleAuditCheck[] = [];
  const schedule: ConvertiblePeriodSnapshot[] = [];
  const warnings: string[] = [];

  const pushCheck = (c: Omit<ConvertibleAuditCheck, "id">) => {
    checks.push({ id: `CONV-${checks.length + 1}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 470-20 / ASU 2020-06 / IAS 32";
  let anySheetMatched = false;
  let hasConversionTerms = false;
  let hasIfConvertedEps = false;
  let hasIas32Bifurcation = false;
  let hasCappedCallOrInduced = false;

  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;

    let maxRow = 0;
    let maxCol = 0;
    const grid = new Map<string, XlsxCellModel>();
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      grid.set(`${cell.row}:${cell.col}`, cell);
    }

    const labelCol = detectLabelColumn(grid, maxRow);

    let headerRow = -1;
    let periods: Array<{ col: number; label: string }> = [];
    for (let r = 1; r <= Math.min(maxRow, 25); r++) {
      const rp: Array<{ col: number; label: string }> = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 30); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const n = getNumericFromCell(cell);
        const s = getStringFromCell(cell);
        if (n !== null && Number.isInteger(n) && n >= 1990 && n <= 2099 && !s) {
          rp.push({ col: c, label: `FY ${n}` });
        } else if (s && isLikelyColumnHeader(s)) {
          rp.push({ col: c, label: s });
        }
      }
      if (rp.length > periods.length) {
        periods = rp;
        headerRow = r;
      }
    }
    if (periods.length === 0) {
      const colCounts = new Map<number, number>();
      for (let r = 1; r <= Math.min(maxRow, 200); r++) {
        const lc = grid.get(`${r}:${labelCol}`);
        if (!lc || !getStringFromCell(lc)) continue;
        for (let c = labelCol + 1; c <= Math.min(maxCol, 15); c++) {
          const cell = grid.get(`${r}:${c}`);
          if (cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null)) {
            colCounts.set(c, (colCounts.get(c) ?? 0) + 1);
          }
        }
      }
      let bestCol = -1;
      let bestCnt = 0;
      for (const [c, cnt] of colCounts.entries()) {
        if (cnt > bestCnt) {
          bestCnt = cnt;
          bestCol = c;
        }
      }
      if (bestCol >= labelCol + 1 && bestCnt >= 2) {
        const hc = grid.get(`1:${bestCol}`) ?? grid.get(`2:${bestCol}`);
        periods = [{ col: bestCol, label: (hc ? getStringFromCell(hc) : "") || "Current Period" }];
        headerRow = 1;
        // RT43-09: Warn if sibling numeric columns were skipped by single-column fallback!
        const extraCols = Array.from(colCounts.entries()).filter(([c, cnt]) => c !== bestCol && cnt >= 2);
        if (extraCols.length > 0) {
          warnings.push(
            `Sheet "${sheet.name}" had unrecognized column headers alongside ${extraCols.length} additional numeric column(s); only column ${colIndexToLetters(bestCol)} was audited.`,
          );
        }
      }
    }
    if (periods.length === 0) continue;

    // RT43-01: Build bannerText strictly from title/header rows (<= headerRow and rows with NO numeric values in data columns),
    // so a single row-level unit label like "Conversion Shares (in billions)" on row 4 NEVER hijacks sheetScale!
    let bannerText = sheet.name + " ";
    const maxBannerRow = Math.max(headerRow, 1);
    for (let r = 1; r <= Math.min(maxRow, Math.max(maxBannerRow, 8)); r++) {
      let rowHasNumericData = false;
      if (r > headerRow) {
        for (const p of periods) {
          const dc = grid.get(`${r}:${p.col}`);
          if (dc && (getNumericFromCell(dc) !== null || getCellErrorString(dc) !== null)) {
            rowHasNumericData = true;
            break;
          }
        }
      }
      if (rowHasNumericData) continue;
      for (let c = 1; c <= Math.min(maxCol, 15); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const st = getStringFromCell(cell);
        if (st) bannerText += st + " ";
      }
    }

    const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const shareScaleInfo = detectShareScaleFromText(bannerText, sheetScale);
    const sheetShareScale = shareScaleInfo.scale;
    // RT43-02: Detect Instrument C (Cash-Par / Net Share Settlement under ASU 2020-06 / ASC 260-10-45-40)!
    const isInstrumentCSheet = /\b(?:instrument\s*c|cash[\s-]*par|net[\s-]*share\s+settle(?:ment|d)?|principal\s+settled\s+in\s+cash)\b/i.test(bannerText);

    const mentionsIas32 = /\bias\s*32\b|\bifrs\s*9\b|\bifrs\b/i.test(bannerText);
    const mentionsAsc470 = /\basc\s*470(?:-20)?\b|\basu\s*2020-06\b|\basc\s*260\b/i.test(bannerText);
    const sheetStd =
      mentionsIas32 && !mentionsAsc470
        ? "IAS 32"
        : mentionsAsc470 && !mentionsIas32
          ? "ASC 470-20 / ASU 2020-06"
          : "ASC 470-20 / ASU 2020-06 / IAS 32";

    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);
    // RT43-12: Decouple shareTol from monetary dollar materiality!
    let shareTol = Math.max(1, sheetShareScale * 0.01);
    const epsTol = 0.01 + 1e-9;

    // Disambiguate duplicate column headers cleanly
    const labelCounts = new Map<string, number>();
    for (const p of periods) labelCounts.set(p.label, (labelCounts.get(p.label) ?? 0) + 1);
    const dupLabels = Array.from(labelCounts.entries()).filter(([, cnt]) => cnt > 1);
    if (dupLabels.length > 0) {
      warnings.push(
        `Sheet "${sheet.name}" has duplicate column header(s) (${dupLabels.map(([l]) => l).join(", ")}); disambiguated by Excel column letter.`,
      );
      periods = periods.map((p) =>
        (labelCounts.get(p.label) ?? 0) > 1 ? { ...p, label: `${p.label} (Col ${colIndexToLetters(p.col)})` } : p,
      );
    }

    interface ExtractedCell {
      value: number;
      rawValue: number;
      hadExplicitRowScale: boolean;
      isPercentFmt: boolean;
      label: string;
      ref: ConvertibleCellRef;
    }
    const seriesByCol = new Map<number, Map<ConvKey, ExtractedCell>>();
    const errByCol = new Map<number, Map<ConvKey, { err: string; label: string; ref: ConvertibleCellRef }>>();
    const matched = new Set<ConvKey>();
    const dupRowWarned = new Set<string>();

    for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 300); r++) {
      const lc = grid.get(`${r}:${labelCol}`);
      const label = lc ? getStringFromCell(lc) : "";
      if (!label) continue;
      const key = classifyConvLabel(label);
      if (!key) continue;

      const rowSc = detectUnitScaleFromText(label);
      const rowShareSc = SHARE_KEYS.has(key) ? detectShareScaleFromText(label, sheetShareScale, true) : null;
      const hadExplicitRowScale = SHARE_KEYS.has(key) ? Boolean(rowShareSc?.explicit) : rowSc !== 1;
      const effSc = UNSCALED_KEYS.has(key)
        ? 1
        : SHARE_KEYS.has(key)
          ? rowShareSc!.scale
          : rowSc !== 1
            ? rowSc
            : sheetScale;

      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell) continue;
        const isPctFmt = isPercentFormatCode(cell.numFmt);
        if (isPctFmt && !PERCENT_KEYS.has(key)) continue;
        const err = getCellErrorString(cell);
        if (err) {
          let ce = errByCol.get(p.col);
          if (!ce) {
            ce = new Map();
            errByCol.set(p.col, ce);
          }
          if (!ce.has(key)) {
            ce.set(key, { err, label, ref: { sheet: sheet.name, address: cell.address, label } });
          }
          matched.add(key);
          continue;
        }
        const rawN = getNumericFromCell(cell);
        if (rawN === null) continue;
        let val = rawN * effSc;
        // RT43-14: Normalize unformatted percentages cleanly (TAX_RATE > 1 && <= 100 -> /100; CONV_PREMIUM_PCT > 1.5 -> /100)!
        if (key === "TAX_RATE" && !isPctFmt && rawN > 1 && rawN <= 100) {
          val = rawN / 100;
        } else if (key === "CONV_PREMIUM_PCT" && !isPctFmt && Math.abs(rawN) > 1.5 && Math.abs(rawN) <= 500) {
          val = rawN / 100;
        }
        let cm = seriesByCol.get(p.col);
        if (!cm) {
          cm = new Map();
          seriesByCol.set(p.col, cm);
        }
        if (!cm.has(key)) {
          cm.set(key, {
            value: val,
            rawValue: rawN,
            hadExplicitRowScale,
            isPercentFmt: isPctFmt,
            label,
            ref: { sheet: sheet.name, address: cell.address, label },
          });
          matched.add(key);
        } else {
          // RT43-19: Warn instead of silently discarding duplicate row labels within the same column!
          const dk = `${sheet.name}\0${p.col}\0${key}`;
          if (!dupRowWarned.has(dk)) {
            dupRowWarned.add(dk);
            warnings.push(
              `Sheet "${sheet.name}" (${p.label}) has duplicate "${key}" row at ${cell.address} ("${label}"); first row retained.`,
            );
          }
        }
      }
    }

    // RT43-01: Detect raw unscaled exact shares entered under a monetary "(in millions)" banner (where sheetShareScale was inherited, not explicit)!
    if (!shareScaleInfo.explicit && sheetShareScale > 1) {
      let unscaledEvidence = false;
      for (const [, cm] of seriesByCol.entries()) {
        const pr = cm.get("PRINCIPAL");
        const cp = cm.get("CONV_PRICE");
        const cs = cm.get("CONV_SHARES");
        if (pr && cp && cs && !cs.hadExplicitRowScale && cp.value > 0) {
          const expSh = pr.value / cp.value;
          if (
            expSh > 0 &&
            Math.abs(cs.rawValue - expSh) / expSh <= 0.05 &&
            Math.abs(cs.value - expSh) / expSh > 10
          ) {
            unscaledEvidence = true;
            break;
          }
        }
        const ni = cm.get("NI_COMMON");
        const bs = cm.get("BASIC_SHARES");
        const be = cm.get("BASIC_EPS");
        if (ni && bs && be && !bs.hadExplicitRowScale && Math.abs(be.value) > 0.01) {
          const expBs = Math.abs(ni.value / be.value);
          if (
            expBs > 0 &&
            Math.abs(Math.abs(bs.rawValue) - expBs) / expBs <= 0.05 &&
            Math.abs(Math.abs(bs.value) - expBs) / expBs > 10
          ) {
            unscaledEvidence = true;
            break;
          }
        }
      }
      if (unscaledEvidence) {
        for (const [, cm] of seriesByCol.entries()) {
          for (const sk of SHARE_KEYS) {
            const c = cm.get(sk);
            if (c && !c.hadExplicitRowScale) {
              c.value = c.rawValue;
            }
          }
        }
        shareTol = 1;
        warnings.push(
          `Sheet "${sheet.name}" reports raw unscaled exact share counts under a ${sheetScale === 1e6 ? "millions" : sheetScale === 1e3 ? "thousands" : "scaled"} currency banner; share rows were audited in exact shares.`,
        );
      }
    }

    // Strict ASC 470-20 / ASU 2020-06 / IAS 32 anchor guard so ordinary debt / cap-table sheets NEVER false-activate!
    const hasConvAnchor =
      matched.has("CONV_PRICE") ||
      matched.has("CONV_RATIO") ||
      matched.has("CONV_SHARES") ||
      matched.has("CONV_VALUE") ||
      matched.has("AFTER_TAX_INT") ||
      matched.has("CONV_INT_PRETAX") ||
      matched.has("EQUITY_COMP") ||
      matched.has("CAPPED_CALL_CAP") ||
      matched.has("CAPPED_CALL_OFFSET") ||
      matched.has("BOND_HEDGE_COST") ||
      matched.has("INDUCED_CONV_EXPENSE");

    const hasVerifiablePair =
      (matched.has("CONV_PRICE") && matched.has("CONV_RATIO")) ||
      (matched.has("PRINCIPAL") && matched.has("CONV_PRICE") && matched.has("CONV_SHARES")) ||
      (matched.has("CONV_SHARES") && matched.has("STOCK_PRICE") && matched.has("CONV_VALUE")) ||
      (matched.has("CONV_PRICE") && matched.has("REF_STOCK_PRICE") && matched.has("CONV_PREMIUM_PCT")) ||
      (matched.has("CONV_INT_PRETAX") && matched.has("TAX_RATE") && matched.has("AFTER_TAX_INT")) ||
      (matched.has("NI_COMMON") && matched.has("AFTER_TAX_INT") && matched.has("ADJ_DILUTED_NI")) ||
      (matched.has("BASIC_SHARES") && matched.has("CONV_SHARES") && matched.has("ADJ_DILUTED_SHARES")) ||
      (matched.has("ADJ_DILUTED_NI") && matched.has("ADJ_DILUTED_SHARES") && matched.has("DILUTED_EPS")) ||
      (matched.has("PRINCIPAL") && matched.has("LIABILITY_COMP") && matched.has("EQUITY_COMP")) ||
      (matched.has("LIABILITY_COMP") && matched.has("NET_CARRYING_VALUE")) ||
      (matched.has("BOND_HEDGE_COST") && matched.has("WARRANT_PROCEEDS") && matched.has("NET_CALL_SPREAD_COST")) ||
      (matched.has("CAPPED_CALL_CAP") && matched.has("CAPPED_CALL_OFFSET")) ||
      (matched.has("INDUCED_TOTAL_FV") && matched.has("INDUCED_ORIG_FV") && matched.has("INDUCED_CONV_EXPENSE")) ||
      (hasConvAnchor && errByCol.size > 0);

    if (!hasConvAnchor || !hasVerifiablePair) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = sheetCurrency;
    seenCurrencies.add(sheetCurrency);
    if (primaryStandard === "ASC 470-20 / ASU 2020-06 / IAS 32" && sheetStd !== "ASC 470-20 / ASU 2020-06 / IAS 32") {
      primaryStandard = sheetStd;
    }

    const orderedPeriods = [...periods].sort((a, b) => {
      const pa = parsePureTemporalPeriod(a.label);
      const pb = parsePureTemporalPeriod(b.label);
      if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
      return a.col - b.col;
    });

    for (const pInfo of orderedPeriods) {
      const m = seriesByCol.get(pInfo.col) ?? new Map<ConvKey, ExtractedCell>();
      const errs = errByCol.get(pInfo.col) ?? new Map<ConvKey, { err: string; label: string; ref: ConvertibleCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      const period = pInfo.label;
      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "CONV_EVAL_ERROR",
          accountKey: "CONV_ERR",
          sheet: sheet.name,
          period,
          title: `Formula Error on ${eInfo.label} (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "Finite numeric value",
          formattedActual: eInfo.err,
          detail: `Cell ${sheet.name}!${eInfo.ref.address} ("${eInfo.label}") evaluated to Excel error ${eInfo.err}.`,
          refs: [eInfo.ref],
        });
      }
      const hasErr = (...keys: ConvKey[]) => keys.some((k) => errs.has(k));

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        principalFace: m.get("PRINCIPAL")?.value,
        conversionPrice: m.get("CONV_PRICE")?.value,
        conversionRatio: m.get("CONV_RATIO")?.value,
        conversionShares: m.get("CONV_SHARES")?.value,
        currentStockPrice: m.get("STOCK_PRICE")?.value,
        referenceStockPrice: m.get("REF_STOCK_PRICE")?.value,
        conversionValue: m.get("CONV_VALUE")?.value,
        conversionPremiumPct: m.get("CONV_PREMIUM_PCT")?.value,
        preTaxConvInterest: m.get("CONV_INT_PRETAX")?.value,
        taxRate: m.get("TAX_RATE")?.value,
        afterTaxIntAddBack: m.get("AFTER_TAX_INT")?.value,
        netIncomeCommon: m.get("NI_COMMON")?.value,
        adjDilutedNetIncome: m.get("ADJ_DILUTED_NI")?.value,
        basicShares: m.get("BASIC_SHARES")?.value,
        otherDilutiveShares: m.get("OTHER_DILUTIVE_SHARES")?.value,
        adjDilutedShares: m.get("ADJ_DILUTED_SHARES")?.value,
        basicEps: m.get("BASIC_EPS")?.value,
        dilutedEps: m.get("DILUTED_EPS")?.value,
        incrementalEps: m.get("INCREMENTAL_EPS")?.value,
        liabilityComponent: m.get("LIABILITY_COMP")?.value,
        equityComponent: m.get("EQUITY_COMP")?.value,
        unamortizedDiscount: m.get("UNAMORT_DISCOUNT")?.value,
        unamortizedDic: m.get("UNAMORT_DIC")?.value,
        netCarryingValue: m.get("NET_CARRYING_VALUE")?.value,
        cappedCallCapPrice: m.get("CAPPED_CALL_CAP")?.value,
        cappedCallOffsetShares: m.get("CAPPED_CALL_OFFSET")?.value,
        bondHedgeCost: m.get("BOND_HEDGE_COST")?.value,
        warrantProceeds: m.get("WARRANT_PROCEEDS")?.value,
        netCallSpreadCost: m.get("NET_CALL_SPREAD_COST")?.value,
        inducedTotalFv: m.get("INDUCED_TOTAL_FV")?.value,
        inducedOrigFv: m.get("INDUCED_ORIG_FV")?.value,
        inducedConvExpense: m.get("INDUCED_CONV_EXPENSE")?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      const principal = m.get("PRINCIPAL");
      const convPrice = m.get("CONV_PRICE");
      const convRatio = m.get("CONV_RATIO");
      const convShares = m.get("CONV_SHARES");
      const stockPrice = m.get("STOCK_PRICE");
      const refStockPrice = m.get("REF_STOCK_PRICE");
      const convValue = m.get("CONV_VALUE");
      const convPremPct = m.get("CONV_PREMIUM_PCT");

      // RT43-13: Domain-bound guards for non-positive Conversion Price & negative Stock Price!
      if (!hasErr("CONV_PRICE") && convPrice && convPrice.value <= 0) {
        hasConversionTerms = true;
        pushCheck({
          kind: "CONV_CONVERSION_TERMS_PROOF",
          accountKey: "CONV_PRICE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Non-Positive Conversion Price (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "> 0",
          formattedActual: fmtPerShare(convPrice.value, sheetCurrency),
          detail: `Conversion Price (${fmtPerShare(convPrice.value, sheetCurrency)}) must be strictly positive.`,
          refs: [convPrice.ref],
        });
      }
      if (!hasErr("STOCK_PRICE") && stockPrice && stockPrice.value < 0) {
        hasConversionTerms = true;
        pushCheck({
          kind: "CONV_CONVERSION_TERMS_PROOF",
          accountKey: "STOCK_PRICE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Negative Stock Price (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: ">= 0",
          formattedActual: fmtPerShare(stockPrice.value, sheetCurrency),
          detail: `Current Stock Price (${fmtPerShare(stockPrice.value, sheetCurrency)}) cannot be negative.`,
          refs: [stockPrice.ref],
        });
      }

      // ── CHECK 1A (RT43-08): Conversion Ratio === Par Base / Conversion Price (supports €100,000, $1,000, $1 par!) ──
      if (!hasErr("CONV_PRICE", "CONV_RATIO") && convPrice && convRatio && convPrice.value > 0) {
        hasConversionTerms = true;
        const { parBase, parUnit } = parseParDenominationFromRatioLabel(convRatio.label);
        const expRatio = parBase / convPrice.value;
        const diff = Math.abs(convRatio.value - expRatio);
        const ok = diff <= Math.max(0.005, expRatio * 1e-4);
        pushCheck({
          kind: "CONV_CONVERSION_TERMS_PROOF",
          accountKey: "CONV_RATIO",
          sheet: sheet.name,
          period,
          title: ok ? `Conversion Ratio per ${parUnit} Par Proof (${period})` : `Conversion Ratio per ${parUnit} Par Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expRatio,
          actualValue: convRatio.value,
          formattedExpected: `${expRatio.toFixed(4)} shs/${parUnit}`,
          formattedActual: `${convRatio.value.toFixed(4)} shs/${parUnit}`,
          detail: ok
            ? `Conversion Ratio (${convRatio.value.toFixed(4)} shares/${parUnit} par) ties to ${parUnit} / Conversion Price (${fmtPerShare(convPrice.value, sheetCurrency)}).`
            : `Expected Conversion Ratio ${expRatio.toFixed(4)} shares per ${parUnit} par (${parUnit} / ${fmtPerShare(convPrice.value, sheetCurrency)}), but schedule reports ${convRatio.value.toFixed(4)}.`,
          refs: [convPrice.ref, convRatio.ref],
        });
      }

      // ── CHECK 1B (RT43-02, RT43-12): Total Conversion Shares (Full Physical OR ASU 2020-06 Instrument C Net-Share Spread!) ──
      if (!hasErr("PRINCIPAL", "CONV_PRICE", "CONV_SHARES", ...(isInstrumentCSheet ? (["STOCK_PRICE"] as ConvKey[]) : [])) && principal && convPrice && convShares && convPrice.value > 0) {
        hasConversionTerms = true;
        const physicalShares = principal.value / convPrice.value;
        const expShares =
          isInstrumentCSheet && stockPrice && stockPrice.value > 0
            ? stockPrice.value <= convPrice.value
              ? 0
              : physicalShares * ((stockPrice.value - convPrice.value) / stockPrice.value)
            : physicalShares;
        const diff = Math.abs(convShares.value - expShares);
        const relTol = sheetShareScale > 1 && shareTol > 1 ? Math.abs(expShares) * 1e-4 : 0;
        const ok = diff <= Math.max(shareTol, relTol);
        pushCheck({
          kind: "CONV_CONVERSION_TERMS_PROOF",
          accountKey: "CONV_SHARES",
          sheet: sheet.name,
          period,
          title: ok
            ? isInstrumentCSheet
              ? `ASU 2020-06 Instrument C Conversion Spread Shares Proof (${period})`
              : `If-Converted Shares Proof (${period})`
            : isInstrumentCSheet
              ? `ASU 2020-06 Instrument C Conversion Spread Shares Break (${period})`
              : `If-Converted Shares Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expShares,
          actualValue: convShares.value,
          formattedExpected: fmtShares(expShares),
          formattedActual: fmtShares(convShares.value),
          detail: ok
            ? isInstrumentCSheet
              ? `Instrument C net-share settlement spread shares (${fmtShares(convShares.value)}) tie to Principal/ConvPrice × max(0, Stock − ConvPrice)/Stock.`
              : `Principal (${fmtCurrency(principal.value, sheetCurrency)}) / Conversion Price (${fmtPerShare(convPrice.value, sheetCurrency)}) ties to Conversion Shares (${fmtShares(convShares.value)}).`
            : `Expected ${fmtShares(expShares)} conversion shares, but schedule reports ${fmtShares(convShares.value)}.`,
          refs: [principal.ref, convPrice.ref, isInstrumentCSheet ? stockPrice?.ref : undefined, convShares.ref].filter(
            (x): x is ConvertibleCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 1C: Conversion Value (Parity) === Conversion Shares × Current Stock Price ──
      const effConvShares =
        convShares?.value ??
        (principal && convPrice && convPrice.value > 0
          ? isInstrumentCSheet && stockPrice && stockPrice.value > 0
            ? stockPrice.value <= convPrice.value
              ? 0
              : (principal.value / convPrice.value) * ((stockPrice.value - convPrice.value) / stockPrice.value)
            : principal.value / convPrice.value
          : undefined);
      const effConvSharesRefs = convShares ? [convShares.ref] : principal && convPrice ? [principal.ref, convPrice.ref] : [];
      const effConvSharesErrKeys: ConvKey[] = convShares ? ["CONV_SHARES"] : ["PRINCIPAL", "CONV_PRICE"];
      if (!hasErr("STOCK_PRICE", "CONV_VALUE", ...effConvSharesErrKeys) && effConvShares !== undefined && stockPrice && stockPrice.value >= 0 && convValue) {
        hasConversionTerms = true;
        const parityShares = isInstrumentCSheet && principal && convPrice && convPrice.value > 0 ? principal.value / convPrice.value : effConvShares;
        const expParity = parityShares * stockPrice.value;
        const diff = Math.abs(convValue.value - expParity);
        const ok = diff <= Math.max(moneyTol, Math.abs(expParity) * 5e-4);
        pushCheck({
          kind: "CONV_CONVERSION_TERMS_PROOF",
          accountKey: "CONV_PARITY",
          sheet: sheet.name,
          period,
          title: ok ? `Conversion Parity Value Proof (${period})` : `Conversion Parity Value Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expParity,
          actualValue: convValue.value,
          formattedExpected: fmtCurrency(expParity, sheetCurrency),
          formattedActual: fmtCurrency(convValue.value, sheetCurrency),
          detail: ok
            ? `Conversion Shares (${fmtShares(parityShares)}) × Stock Price (${fmtPerShare(stockPrice.value, sheetCurrency)}) ties to Conversion Parity Value (${fmtCurrency(convValue.value, sheetCurrency)}).`
            : `Expected Conversion Parity Value ${fmtCurrency(expParity, sheetCurrency)}, but schedule reports ${fmtCurrency(convValue.value, sheetCurrency)}.`,
          refs: [...effConvSharesRefs, stockPrice.ref, convValue.ref],
        });
      }

      // ── CHECK 1D (RT43-14): Initial Conversion Premium % === (Conversion Price - Reference Stock Price) / Reference Stock Price ──
      if (!hasErr("CONV_PRICE", "REF_STOCK_PRICE", "CONV_PREMIUM_PCT") && convPrice && refStockPrice && convPremPct && refStockPrice.value > 0) {
        hasConversionTerms = true;
        const expPrem = (convPrice.value - refStockPrice.value) / refStockPrice.value;
        // RT43-14: Resolve unformatted (1.0, 1.5] whole-percent ambiguity cleanly!
        let actPrem = convPremPct.value;
        if (
          !convPremPct.isPercentFmt &&
          Math.abs(convPremPct.rawValue) > 1.0 &&
          Math.abs(convPremPct.rawValue) <= 1.5 &&
          Math.abs(convPremPct.rawValue / 100 - expPrem) < Math.abs(convPremPct.rawValue - expPrem)
        ) {
          actPrem = convPremPct.rawValue / 100;
        }
        const diff = Math.abs(actPrem - expPrem);
        const ok = diff <= 0.0025;
        pushCheck({
          kind: "CONV_CONVERSION_TERMS_PROOF",
          accountKey: "CONV_PREMIUM",
          sheet: sheet.name,
          period,
          title: ok ? `Initial Conversion Premium % Proof (${period})` : `Initial Conversion Premium % Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expPrem,
          actualValue: actPrem,
          formattedExpected: fmtPct(expPrem),
          formattedActual: fmtPct(actPrem),
          detail: ok
            ? `(Conversion Price ${fmtPerShare(convPrice.value, sheetCurrency)} − Reference Stock Price ${fmtPerShare(refStockPrice.value, sheetCurrency)}) / Reference Price ties to Conversion Premium (${fmtPct(actPrem)}).`
            : `Expected Conversion Premium ${fmtPct(expPrem)}, but schedule reports ${fmtPct(actPrem)}.`,
          refs: [convPrice.ref, refStockPrice.ref, convPremPct.ref],
        });
      }

      // ── CHECK 2: ASU 2020-06 If-Converted Diluted EPS & Anti-Dilution Guard ──
      const intPre = m.get("CONV_INT_PRETAX");
      const taxRate = m.get("TAX_RATE");
      const afterTaxInt = m.get("AFTER_TAX_INT");
      const niCommon = m.get("NI_COMMON");
      const adjDilNi = m.get("ADJ_DILUTED_NI");
      const basicShs = m.get("BASIC_SHARES");
      const otherDilShs = m.get("OTHER_DILUTIVE_SHARES");
      const adjDilShs = m.get("ADJ_DILUTED_SHARES");
      const basicEps = m.get("BASIC_EPS");
      const dilutedEps = m.get("DILUTED_EPS");
      const incrEpsCell = m.get("INCREMENTAL_EPS");

      // RT43-13: Tax Rate domain guard [0%, 100%]
      if (!hasErr("TAX_RATE") && taxRate && (taxRate.value < 0 || taxRate.value > 1)) {
        hasIfConvertedEps = true;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "TAX_RATE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Tax Rate Outside 0%–100% Bounds (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "0.00% .. 100.00%",
          formattedActual: fmtPct(taxRate.value),
          detail: `Tax rate (${fmtPct(taxRate.value)}) is outside valid [0%, 100%] domain.`,
          refs: [taxRate.ref],
        });
      }

      // 2A (RT43-02, RT43-13): After-Tax Interest Add-Back === $0 (Instrument C) OR Pre-Tax Convertible Interest * (1 - Tax Rate)
      if (
        !hasErr("CONV_INT_PRETAX", "TAX_RATE", "AFTER_TAX_INT") &&
        afterTaxInt &&
        (isInstrumentCSheet || (intPre && taxRate && taxRate.value >= 0 && taxRate.value <= 1))
      ) {
        hasIfConvertedEps = true;
        const expAtInt = isInstrumentCSheet ? 0 : Math.abs(intPre!.value) * (1 - taxRate!.value);
        const diff = Math.abs(afterTaxInt.value - expAtInt);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "AFTER_TAX_INT",
          sheet: sheet.name,
          period,
          title: ok
            ? isInstrumentCSheet
              ? `ASU 2020-06 Instrument C Zero Interest Add-Back Proof (${period})`
              : `ASU 2020-06 After-Tax Interest Add-Back Proof (${period})`
            : isInstrumentCSheet
              ? `ASU 2020-06 Instrument C Interest Add-Back Break (${period})`
              : `ASU 2020-06 After-Tax Interest Add-Back Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAtInt,
          actualValue: afterTaxInt.value,
          formattedExpected: fmtCurrency(expAtInt, sheetCurrency),
          formattedActual: fmtCurrency(afterTaxInt.value, sheetCurrency),
          detail: ok
            ? isInstrumentCSheet
              ? `Instrument C mandatory cash-par settlement properly excludes interest add-back ($0.00).`
              : `Pre-Tax Convertible Interest (${fmtCurrency(Math.abs(intPre!.value), sheetCurrency)}) × (1 − ${fmtPct(taxRate!.value)}) ties to After-Tax Interest Add-Back (${fmtCurrency(afterTaxInt.value, sheetCurrency)}).`
            : `Expected After-Tax Interest Add-Back ${fmtCurrency(expAtInt, sheetCurrency)}, but schedule reports ${fmtCurrency(afterTaxInt.value, sheetCurrency)}.`,
          refs: [intPre?.ref, taxRate?.ref, afterTaxInt.ref].filter((x): x is ConvertibleCellRef => Boolean(x)),
        });
      }

      // RT43-04: Explicit BASIC_EPS === NI_COMMON / BASIC_SHARES Proof!
      const computedBasicEps =
        !hasErr("NI_COMMON", "BASIC_SHARES") && niCommon && basicShs && basicShs.value > 0
          ? niCommon.value / basicShs.value
          : undefined;
      if (!hasErr("NI_COMMON", "BASIC_SHARES", "BASIC_EPS") && computedBasicEps !== undefined && basicEps) {
        hasIfConvertedEps = true;
        const diff = Math.abs(basicEps.value - computedBasicEps);
        const ok = diff <= epsTol;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "BASIC_EPS",
          sheet: sheet.name,
          period,
          title: ok ? `Basic EPS Proof (${period})` : `Basic EPS Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: computedBasicEps,
          actualValue: basicEps.value,
          formattedExpected: fmtPerShare(computedBasicEps, sheetCurrency),
          formattedActual: fmtPerShare(basicEps.value, sheetCurrency),
          detail: ok
            ? `Net Income Available to Common (${fmtCurrency(niCommon!.value, sheetCurrency)}) / Basic Shares (${fmtShares(basicShs!.value)}) ties to Basic EPS (${fmtPerShare(basicEps.value, sheetCurrency)}).`
            : `Expected Basic EPS ${fmtPerShare(computedBasicEps, sheetCurrency)}, but schedule reports ${fmtPerShare(basicEps.value, sheetCurrency)}.`,
          refs: [niCommon!.ref, basicShs!.ref, basicEps.ref],
        });
      }

      // RT43-03, RT43-04 & RT43-10: Compute effective Basic EPS & ASC 260-10-45-18 Sequential Baseline EPS (after $0-impact RSUs/options)!
      // NEVER let a broken BASIC_EPS override computed NI_COMMON/BASIC_SHARES, and NEVER decide anti-dilution when decision inputs have Excel errors!
      const antiDilDecisionHasErr = hasErr(
        "NI_COMMON",
        "BASIC_EPS",
        "BASIC_SHARES",
        "OTHER_DILUTIVE_SHARES",
        "CONV_INT_PRETAX",
        "TAX_RATE",
        "AFTER_TAX_INT",
        "INCREMENTAL_EPS",
        ...effConvSharesErrKeys,
      );
      const effAtInt =
        afterTaxInt?.value ??
        (isInstrumentCSheet ? 0 : intPre && taxRate && taxRate.value >= 0 && taxRate.value <= 1 ? Math.abs(intPre.value) * (1 - taxRate.value) : undefined);
      const effBasicEps = computedBasicEps ?? basicEps?.value;
      // ASC 260-10-45-18: More-dilutive $0-numerator securities (otherDilShs) rank BEFORE convertibles!
      const seqBaselineEps =
        niCommon && niCommon.value > 0 && basicShs && basicShs.value > 0 && otherDilShs && otherDilShs.value > 0
          ? niCommon.value / (basicShs.value + otherDilShs.value)
          : effBasicEps;
      const effIncrEps =
        effAtInt !== undefined && effConvShares !== undefined && effConvShares > 0
          ? effAtInt / effConvShares
          : incrEpsCell?.value;
      const isAntiDilutive =
        (niCommon !== undefined && niCommon.value < 0) ||
        (seqBaselineEps !== undefined && effIncrEps !== undefined && effIncrEps > seqBaselineEps + 1e-6);

      if (incrEpsCell && effAtInt !== undefined && effConvShares !== undefined && effConvShares > 0 && !hasErr("INCREMENTAL_EPS", "AFTER_TAX_INT", "CONV_INT_PRETAX", "TAX_RATE", ...effConvSharesErrKeys)) {
        hasIfConvertedEps = true;
        const expIncr = effAtInt / effConvShares;
        const diff = Math.abs(incrEpsCell.value - expIncr);
        const ok = diff <= epsTol;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "INCREMENTAL_EPS",
          sheet: sheet.name,
          period,
          title: ok ? `If-Converted Incremental EPS Proof (${period})` : `If-Converted Incremental EPS Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expIncr,
          actualValue: incrEpsCell.value,
          formattedExpected: fmtPerShare(expIncr, sheetCurrency),
          formattedActual: fmtPerShare(incrEpsCell.value, sheetCurrency),
          detail: ok
            ? `Incremental EPS (${fmtPerShare(incrEpsCell.value, sheetCurrency)}) ties to After-Tax Interest / Conversion Shares.`
            : `Expected Incremental EPS ${fmtPerShare(expIncr, sheetCurrency)}, but schedule reports ${fmtPerShare(incrEpsCell.value, sheetCurrency)}.`,
          refs: [afterTaxInt?.ref, ...effConvSharesRefs, incrEpsCell.ref].filter((x): x is ConvertibleCellRef => Boolean(x)),
        });
      }

      // 2B (RT43-10): Adjusted Diluted Net Income & Adjusted Diluted Shares (guarded against antiDilDecisionHasErr!)
      if (!antiDilDecisionHasErr && !hasErr("ADJ_DILUTED_NI") && niCommon && afterTaxInt && adjDilNi) {
        hasIfConvertedEps = true;
        const expAdjNi = isAntiDilutive ? niCommon.value : niCommon.value + afterTaxInt.value;
        const diff = Math.abs(adjDilNi.value - expAdjNi);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "ADJ_DILUTED_NI",
          sheet: sheet.name,
          period,
          title: ok
            ? isAntiDilutive
              ? `ASU 2020-06 Anti-Dilutive Numerator Exclusion Proof (${period})`
              : `ASU 2020-06 If-Converted Numerator Proof (${period})`
            : isAntiDilutive
              ? `ASC 260-10-45-17 Anti-Dilutive Interest Improperly Added to Diluted NI (${period})`
              : `ASU 2020-06 If-Converted Numerator Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAdjNi,
          actualValue: adjDilNi.value,
          formattedExpected: fmtCurrency(expAdjNi, sheetCurrency),
          formattedActual: fmtCurrency(adjDilNi.value, sheetCurrency),
          detail: ok
            ? isAntiDilutive
              ? `Convertible is anti-dilutive (Incremental EPS ${effIncrEps !== undefined ? fmtPerShare(effIncrEps, sheetCurrency) : "N/A"} > baseline ${seqBaselineEps !== undefined ? fmtPerShare(seqBaselineEps, sheetCurrency) : "N/A"} or Net Loss); Adjusted Diluted NI (${fmtCurrency(adjDilNi.value, sheetCurrency)}) properly excludes After-Tax Interest Add-Back.`
              : `Net Income Available to Common (${fmtCurrency(niCommon.value, sheetCurrency)}) + After-Tax Interest Add-Back (${fmtCurrency(afterTaxInt.value, sheetCurrency)}) ties to Adjusted Diluted NI (${fmtCurrency(adjDilNi.value, sheetCurrency)}).`
            : isAntiDilutive
              ? `Convertible is anti-dilutive (Incremental EPS ${effIncrEps !== undefined ? fmtPerShare(effIncrEps, sheetCurrency) : "N/A"} > baseline ${seqBaselineEps !== undefined ? fmtPerShare(seqBaselineEps, sheetCurrency) : "N/A"} or Net Loss); expected Adjusted Diluted NI ${fmtCurrency(expAdjNi, sheetCurrency)}, but schedule reports ${fmtCurrency(adjDilNi.value, sheetCurrency)}.`
              : `Expected Adjusted Diluted NI ${fmtCurrency(expAdjNi, sheetCurrency)}, but schedule reports ${fmtCurrency(adjDilNi.value, sheetCurrency)}.`,
          refs: [niCommon.ref, afterTaxInt.ref, adjDilNi.ref],
        });
      }

      if (!antiDilDecisionHasErr && !hasErr("ADJ_DILUTED_SHARES") && basicShs && effConvShares !== undefined && adjDilShs) {
        hasIfConvertedEps = true;
        const otherSh = isAntiDilutive && niCommon !== undefined && niCommon.value < 0 ? 0 : (otherDilShs?.value ?? 0);
        const expDilSh = isAntiDilutive ? basicShs.value + otherSh : basicShs.value + otherSh + effConvShares;
        const diff = Math.abs(adjDilShs.value - expDilSh);
        const ok = diff <= shareTol;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "ADJ_DILUTED_SHARES",
          sheet: sheet.name,
          period,
          title: ok
            ? isAntiDilutive
              ? `ASU 2020-06 Anti-Dilutive Share Exclusion Proof (${period})`
              : `ASU 2020-06 If-Converted Denominator Proof (${period})`
            : isAntiDilutive
              ? `ASC 260-10-45-17 Anti-Dilutive Convertible Shares Improperly Included (${period})`
              : `ASU 2020-06 If-Converted Denominator Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expDilSh,
          actualValue: adjDilShs.value,
          formattedExpected: fmtShares(expDilSh),
          formattedActual: fmtShares(adjDilShs.value),
          detail: ok
            ? isAntiDilutive
              ? `Convertible is anti-dilutive; Adjusted Diluted Shares (${fmtShares(adjDilShs.value)}) properly excludes conversion shares.`
              : `Basic Shares (${fmtShares(basicShs.value)})${otherSh ? ` + Other Dilutive (${fmtShares(otherSh)})` : ""} + Conversion Shares (${fmtShares(effConvShares)}) ties to Adjusted Diluted Shares (${fmtShares(adjDilShs.value)}).`
            : `Expected Adjusted Diluted Shares ${fmtShares(expDilSh)}, but schedule reports ${fmtShares(adjDilShs.value)}.`,
          refs: [basicShs.ref, otherDilShs?.ref, ...effConvSharesRefs, adjDilShs.ref].filter((x): x is ConvertibleCellRef => Boolean(x)),
        });
      }

      // 2C (RT43-03, RT43-17): Diluted EPS Proof & Anti-Dilution Cap (`Diluted EPS <= seqBaselineEps`!)
      if (!hasErr("ADJ_DILUTED_NI", "ADJ_DILUTED_SHARES", "DILUTED_EPS") && adjDilNi && adjDilShs && adjDilShs.value > 0 && dilutedEps) {
        hasIfConvertedEps = true;
        const expEps = adjDilNi.value / adjDilShs.value;
        const diff = Math.abs(dilutedEps.value - expEps);
        const ok = diff <= epsTol;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "DILUTED_EPS",
          sheet: sheet.name,
          period,
          title: ok ? `If-Converted Diluted EPS Proof (${period})` : `If-Converted Diluted EPS Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEps,
          actualValue: dilutedEps.value,
          formattedExpected: fmtPerShare(expEps, sheetCurrency),
          formattedActual: fmtPerShare(dilutedEps.value, sheetCurrency),
          detail: ok
            ? `Adjusted Diluted NI (${fmtCurrency(adjDilNi.value, sheetCurrency)}) / Adjusted Diluted Shares (${fmtShares(adjDilShs.value)}) ties to Diluted EPS (${fmtPerShare(dilutedEps.value, sheetCurrency)}).`
            : `Expected Diluted EPS ${fmtPerShare(expEps, sheetCurrency)}, but schedule reports ${fmtPerShare(dilutedEps.value, sheetCurrency)}.`,
          refs: [adjDilNi.ref, adjDilShs.ref, dilutedEps.ref],
        });
      }
      const capCheckErrKeys: ConvKey[] = computedBasicEps !== undefined ? ["NI_COMMON", "BASIC_SHARES", "OTHER_DILUTIVE_SHARES", "DILUTED_EPS"] : ["BASIC_EPS", "DILUTED_EPS"];
      if (!hasErr(...capCheckErrKeys) && seqBaselineEps !== undefined && dilutedEps && dilutedEps.value > seqBaselineEps + epsTol) {
        hasIfConvertedEps = true;
        pushCheck({
          kind: "CONV_IF_CONVERTED_EPS_PROOF",
          accountKey: "ANTIDILUTION_CAP",
          sheet: sheet.name,
          period,
          title: `ASC 260-10-45-17 Anti-Dilutive Diluted EPS Exceeds Basic EPS (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: seqBaselineEps,
          actualValue: dilutedEps.value,
          formattedExpected: `<= ${fmtPerShare(seqBaselineEps, sheetCurrency)}`,
          formattedActual: fmtPerShare(dilutedEps.value, sheetCurrency),
          detail: `Reported Diluted EPS (${fmtPerShare(dilutedEps.value, sheetCurrency)}) exceeds ${otherDilShs && otherDilShs.value > 0 ? "sequential baseline Diluted EPS" : "Basic EPS"} (${fmtPerShare(seqBaselineEps, sheetCurrency)}) — anti-dilutive convertible must be excluded under ASC 260-10-45-17/18.`,
          refs: [basicEps?.ref, niCommon?.ref, basicShs?.ref, otherDilShs?.ref, dilutedEps.ref].filter(
            (x): x is ConvertibleCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 3: IAS 32 Liability / Equity Bifurcation & Net Carrying Value ──
      const liabComp = m.get("LIABILITY_COMP");
      const eqComp = m.get("EQUITY_COMP");
      const unamDisc = m.get("UNAMORT_DISCOUNT");
      const unamDic = m.get("UNAMORT_DIC");
      const netCv = m.get("NET_CARRYING_VALUE");

      if (!hasErr("PRINCIPAL", "LIABILITY_COMP", "EQUITY_COMP") && principal && liabComp && eqComp) {
        hasIas32Bifurcation = true;
        const expSum = liabComp.value + eqComp.value;
        const diff = Math.abs(principal.value - expSum);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONV_IAS32_BIFURCATION_PROOF",
          accountKey: "IAS32_BIFURCATION",
          sheet: sheet.name,
          period,
          title: ok ? `IAS 32 Liability + Equity Bifurcation Proof (${period})` : `IAS 32 Liability + Equity Bifurcation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: principal.value,
          actualValue: expSum,
          formattedExpected: fmtCurrency(principal.value, sheetCurrency),
          formattedActual: fmtCurrency(expSum, sheetCurrency),
          detail: ok
            ? `Liability Component (${fmtCurrency(liabComp.value, sheetCurrency)}) + Equity Conversion Option (${fmtCurrency(eqComp.value, sheetCurrency)}) ties to Gross Principal (${fmtCurrency(principal.value, sheetCurrency)}).`
            : `Liability (${fmtCurrency(liabComp.value, sheetCurrency)}) + Equity (${fmtCurrency(eqComp.value, sheetCurrency)}) = ${fmtCurrency(expSum, sheetCurrency)}, which does not tie to Principal (${fmtCurrency(principal.value, sheetCurrency)}).`,
          refs: [principal.ref, liabComp.ref, eqComp.ref],
        });
      }

      if (netCv && (liabComp || (principal && (unamDisc || unamDic)))) {
        const baseCell = liabComp ?? principal!;
        const baseKey: ConvKey = liabComp ? "LIABILITY_COMP" : "PRINCIPAL";
        const discUsed = !liabComp ? unamDisc : undefined;
        const cvErrKeys: ConvKey[] = [
          baseKey,
          "NET_CARRYING_VALUE",
          ...(discUsed ? (["UNAMORT_DISCOUNT"] as ConvKey[]) : []),
          ...(unamDic ? (["UNAMORT_DIC"] as ConvKey[]) : []),
        ];
        if (!hasErr(...cvErrKeys)) {
          hasIas32Bifurcation = true;
          const expCv = baseCell.value - Math.abs(discUsed?.value ?? 0) - Math.abs(unamDic?.value ?? 0);
          const diff = Math.abs(netCv.value - expCv);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CONV_IAS32_BIFURCATION_PROOF",
            accountKey: "CONV_CARRYING_VALUE",
            sheet: sheet.name,
            period,
            title: ok ? `Convertible Debt Net Carrying Value Proof (${period})` : `Convertible Debt Net Carrying Value Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expCv,
            actualValue: netCv.value,
            formattedExpected: fmtCurrency(expCv, sheetCurrency),
            formattedActual: fmtCurrency(netCv.value, sheetCurrency),
            detail: ok
              ? `Net Carrying Value (${fmtCurrency(netCv.value, sheetCurrency)}) ties to ${liabComp ? "Liability Component" : "Principal"} net of unamortized discount/issuance costs.`
              : `Expected Convertible Net Carrying Value ${fmtCurrency(expCv, sheetCurrency)}, but schedule reports ${fmtCurrency(netCv.value, sheetCurrency)}.`,
            refs: [baseCell.ref, discUsed?.ref, unamDic?.ref, netCv.ref].filter((x): x is ConvertibleCellRef => Boolean(x)),
          });
        }
      }

      // ── CHECK 4: Capped Call / Bond Hedge + Warrant Overlay & ASC 470-20-40-16 Induced Conversion ──
      const hedgeCost = m.get("BOND_HEDGE_COST");
      const warrantProc = m.get("WARRANT_PROCEEDS");
      const netSpreadCost = m.get("NET_CALL_SPREAD_COST");
      if (!hasErr("BOND_HEDGE_COST", "WARRANT_PROCEEDS", "NET_CALL_SPREAD_COST") && hedgeCost && warrantProc && netSpreadCost) {
        hasCappedCallOrInduced = true;
        const expNetCost = Math.abs(hedgeCost.value) - Math.abs(warrantProc.value);
        const diff = Math.abs(netSpreadCost.value - expNetCost);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONV_CAPPED_CALL_AND_INDUCED_PROOF",
          accountKey: "CALL_SPREAD_COST",
          sheet: sheet.name,
          period,
          title: ok ? `Bond Hedge + Warrant Net Call Spread Cost Proof (${period})` : `Bond Hedge + Warrant Net Call Spread Cost Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNetCost,
          actualValue: netSpreadCost.value,
          formattedExpected: fmtCurrency(expNetCost, sheetCurrency),
          formattedActual: fmtCurrency(netSpreadCost.value, sheetCurrency),
          detail: ok
            ? `Bond Hedge Cost (${fmtCurrency(Math.abs(hedgeCost.value), sheetCurrency)}) − Warrant Proceeds (${fmtCurrency(Math.abs(warrantProc.value), sheetCurrency)}) ties to Net Call Spread Cost (${fmtCurrency(netSpreadCost.value, sheetCurrency)}).`
            : `Expected Net Call Spread Cost ${fmtCurrency(expNetCost, sheetCurrency)}, but schedule reports ${fmtCurrency(netSpreadCost.value, sheetCurrency)}.`,
          refs: [hedgeCost.ref, warrantProc.ref, netSpreadCost.ref],
        });
      }

      const capPrice = m.get("CAPPED_CALL_CAP");
      const capOffset = m.get("CAPPED_CALL_OFFSET");
      // RT43-13: Flag invalid Capped Call Cap Price <= Conversion Price instead of silently skipping!
      if (!hasErr("CAPPED_CALL_CAP", "CONV_PRICE") && capPrice && convPrice && convPrice.value > 0 && capPrice.value <= convPrice.value) {
        hasCappedCallOrInduced = true;
        pushCheck({
          kind: "CONV_CAPPED_CALL_AND_INDUCED_PROOF",
          accountKey: "CAPPED_CALL_CAP_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Capped Call Cap Price <= Conversion Strike (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `> ${fmtPerShare(convPrice.value, sheetCurrency)}`,
          formattedActual: fmtPerShare(capPrice.value, sheetCurrency),
          detail: `Capped Call Cap Price (${fmtPerShare(capPrice.value, sheetCurrency)}) must strictly exceed Conversion Price (${fmtPerShare(convPrice.value, sheetCurrency)}).`,
          refs: [convPrice.ref, capPrice.ref],
        });
      }
      if (
        !hasErr("CAPPED_CALL_CAP", "CAPPED_CALL_OFFSET", "CONV_PRICE", "STOCK_PRICE", ...effConvSharesErrKeys) &&
        capPrice &&
        capOffset &&
        convPrice &&
        stockPrice &&
        stockPrice.value >= 0 &&
        effConvShares !== undefined &&
        capPrice.value > convPrice.value
      ) {
        hasCappedCallOrInduced = true;
        const effPx = Math.min(stockPrice.value, capPrice.value);
        const capBaseShares = isInstrumentCSheet && principal && convPrice.value > 0 ? principal.value / convPrice.value : effConvShares;
        const expOffset = effPx <= convPrice.value ? 0 : capBaseShares * ((effPx - convPrice.value) / effPx);
        const diff = Math.abs(capOffset.value - expOffset);
        const ok = diff <= Math.max(shareTol, Math.abs(expOffset) * 1e-3);
        pushCheck({
          kind: "CONV_CAPPED_CALL_AND_INDUCED_PROOF",
          accountKey: "CAPPED_CALL_OFFSET",
          sheet: sheet.name,
          period,
          title: ok ? `Capped Call Anti-Dilution Share Offset Proof (${period})` : `Capped Call Anti-Dilution Share Offset Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expOffset,
          actualValue: capOffset.value,
          formattedExpected: fmtShares(expOffset),
          formattedActual: fmtShares(capOffset.value),
          detail: ok
            ? `Capped Call anti-dilution offset (${fmtShares(capOffset.value)}) at stock price ${fmtPerShare(stockPrice.value, sheetCurrency)} (strike ${fmtPerShare(convPrice.value, sheetCurrency)}, cap ${fmtPerShare(capPrice.value, sheetCurrency)}) ties exactly.`
            : `Expected Capped Call share offset ${fmtShares(expOffset)} at stock price ${fmtPerShare(stockPrice.value, sheetCurrency)} (capped at ${fmtPerShare(capPrice.value, sheetCurrency)}), but schedule reports ${fmtShares(capOffset.value)}.`,
          refs: [convPrice.ref, capPrice.ref, stockPrice.ref, ...effConvSharesRefs, capOffset.ref],
        });
      }

      const indTot = m.get("INDUCED_TOTAL_FV");
      const indOrig = m.get("INDUCED_ORIG_FV");
      const indExp = m.get("INDUCED_CONV_EXPENSE");
      if (!hasErr("INDUCED_TOTAL_FV", "INDUCED_ORIG_FV", "INDUCED_CONV_EXPENSE") && indTot && indOrig && indExp) {
        hasCappedCallOrInduced = true;
        // RT43-13: Under ASC 470-20-40-16, induced conversion applies ONLY to sweeteners (Total FV >= Original FV);
        // Total FV < Original FV is debt extinguishment (not negative induced conversion expense)!
        if (indTot.value < indOrig.value - moneyTol) {
          pushCheck({
            kind: "CONV_CAPPED_CALL_AND_INDUCED_PROOF",
            accountKey: "INDUCED_CONV",
            sheet: sheet.name,
            period,
            title: `ASC 470-20-40-16 Extinguishment Guard: Consideration FV Below Original Terms (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: indExp.value,
            formattedExpected: ">= $0.00 (Extinguishment eval)",
            formattedActual: fmtCurrency(indExp.value, sheetCurrency),
            detail: `Total Consideration FV (${fmtCurrency(indTot.value, sheetCurrency)}) is below Original Terms Securities FV (${fmtCurrency(indOrig.value, sheetCurrency)}) — induced conversion expense cannot be negative; evaluate as debt extinguishment under ASC 470-50.`,
            refs: [indTot.ref, indOrig.ref, indExp.ref],
          });
        } else {
          const expInd = indTot.value - indOrig.value;
          const diff = Math.abs(indExp.value - expInd);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CONV_CAPPED_CALL_AND_INDUCED_PROOF",
            accountKey: "INDUCED_CONV",
            sheet: sheet.name,
            period,
            title: ok ? `ASC 470-20-40-16 Induced Conversion Expense Proof (${period})` : `ASC 470-20-40-16 Induced Conversion Expense Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expInd,
            actualValue: indExp.value,
            formattedExpected: fmtCurrency(expInd, sheetCurrency),
            formattedActual: fmtCurrency(indExp.value, sheetCurrency),
            detail: ok
              ? `Total Consideration FV (${fmtCurrency(indTot.value, sheetCurrency)}) − Original Terms Securities FV (${fmtCurrency(indOrig.value, sheetCurrency)}) ties to Induced Conversion Expense (${fmtCurrency(indExp.value, sheetCurrency)}).`
              : `Expected Induced Conversion Expense ${fmtCurrency(expInd, sheetCurrency)}, but schedule reports ${fmtCurrency(indExp.value, sheetCurrency)}.`,
            refs: [indTot.ref, indOrig.ref, indExp.ref],
          });
        }
      }

      // ── CHECK 5: In-the-Money / Parity & Material Dilution Overhang Watches ──
      if (!hasErr("STOCK_PRICE", "CONV_PRICE") && stockPrice && convPrice && convPrice.value > 0 && stockPrice.value >= convPrice.value) {
        const itmPct = (stockPrice.value - convPrice.value) / convPrice.value;
        pushCheck({
          kind: "CONV_MONEYNESS_WATCH",
          accountKey: "ITM_WATCH",
          sheet: sheet.name,
          period,
          title: `Convertible In-the-Money / Parity Watch (+${fmtPct(itmPct)}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: convPrice.value,
          actualValue: stockPrice.value,
          formattedExpected: `< ${fmtPerShare(convPrice.value, sheetCurrency)}`,
          formattedActual: fmtPerShare(stockPrice.value, sheetCurrency),
          detail: `Stock price (${fmtPerShare(stockPrice.value, sheetCurrency)}) is at or above Conversion Price (${fmtPerShare(convPrice.value, sheetCurrency)}) — verify early conversion / net-share settlement cash liquidity and Capped Call hedge coverage.`,
          refs: [stockPrice.ref, convPrice.ref],
        });
      }
      if (!hasErr("BASIC_SHARES", ...effConvSharesErrKeys) && basicShs && basicShs.value > 0 && effConvShares !== undefined) {
        const overhang = effConvShares / basicShs.value;
        if (overhang > 0.1) {
          pushCheck({
            kind: "CONV_MONEYNESS_WATCH",
            accountKey: "OVERHANG_WATCH",
            sheet: sheet.name,
            period,
            title: `Material Convertible Dilution Overhang Watch (${fmtPct(overhang)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.1,
            actualValue: overhang,
            formattedExpected: "<= 10.00%",
            formattedActual: fmtPct(overhang),
            detail: `If-converted shares (${fmtShares(effConvShares)}) represent ${fmtPct(overhang)} of Basic Shares (${fmtShares(basicShs.value)}) — material equity overhang for IC underwriting.`,
            refs: [...effConvSharesRefs, basicShs.ref],
          });
        }
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across ASC 470-20 / IAS 32 convertible debt schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ConvertibleDebtAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedSched = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    return a.periodIndex - b.periodIndex;
  });
  const rev = [...sortedSched].reverse();
  const latestPrinc = rev.find((s) => s.principalFace !== undefined);
  const latestConvPx = rev.find((s) => s.conversionPrice !== undefined);
  const latestConvSh = rev.find((s) => s.conversionShares !== undefined);
  const latestEps = rev.find((s) => s.dilutedEps !== undefined);

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      periodCount: schedule.length,
      hasConversionTerms,
      hasIfConvertedEps,
      hasIas32Bifurcation,
      hasCappedCallOrInduced,
      latestPrincipalFace: latestPrinc?.principalFace,
      latestPrincipalCurrency: latestPrinc?.currency ?? primaryCurrency ?? wbCurrency,
      latestConversionPrice: latestConvPx?.conversionPrice,
      latestConversionPriceCurrency: latestConvPx?.currency ?? primaryCurrency ?? wbCurrency,
      latestConversionShares: latestConvSh?.conversionShares,
      latestDilutedEps: latestEps?.dilutedEps,
      latestDilutedEpsCurrency: latestEps?.currency ?? primaryCurrency ?? wbCurrency,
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
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "")
    .replace(/[\r\n\t]+/g, " ")
    .replace(/\|/g, "\\|")
    .trim();
}

export function buildConvertibleDebtAuditMemoMarkdown(
  report: ConvertibleDebtAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt & If-Converted EPS Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${mdCell(report.metrics.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)} · **Periods / Tranches Audited:** ${report.metrics.periodCount}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (report.metrics.latestPrincipalFace !== undefined) {
    lines.push(
      `- **Convertible Principal Face:** ${fmtCurrency(report.metrics.latestPrincipalFace, report.metrics.latestPrincipalCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestConversionPrice !== undefined) {
    lines.push(
      `- **Conversion Price:** ${fmtPerShare(report.metrics.latestConversionPrice, report.metrics.latestConversionPriceCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestConversionShares !== undefined) {
    lines.push(`- **If-Converted Shares:** ${fmtShares(report.metrics.latestConversionShares)}`);
  }
  if (report.metrics.latestDilutedEps !== undefined) {
    lines.push(`- **If-Converted Diluted EPS:** ${fmtPerShare(report.metrics.latestDilutedEps, report.metrics.latestDilutedEpsCurrency ?? ccy)}`);
  }
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push("", "## Audit Checks", "| ID | Period | Check | Expected | Actual | Status |", "| --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period ?? "—")} | ${mdCell(c.title)} | ${mdCell(c.formattedExpected ?? "—")} | ${mdCell(c.formattedActual ?? "—")} | **${c.status}** |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  lines.push(
    "",
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 470-20 / ASU 2020-06 / IAS 32 convertible debt & If-Converted EPS verifier)._`,
  );
  return lines.join("\n");
}
