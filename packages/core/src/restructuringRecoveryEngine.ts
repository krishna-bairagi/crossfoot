/**
 * Crossfoot v13.5.0 — Enterprise Platform Super-Engine #13:
 * Institutional Chapter 11 Restructuring, Distressed Debt Recovery Waterfall,
 * Absolute Priority Rule (APR / §1129(b)) & Fulfillment-of-Claims Audit Engine.
 *
 * 100% Deterministic · Zero-Upload · XLSX + CSV + PDF Parity.
 * Built for Restructuring Investment Banking (HL / PJT / Lazard / Evercore / Moelis RX)
 * & Distressed Credit Desks (Oaktree / Centerbridge / Apollo / Silver Point).
 *
 * Proves:
 *  1. Reorganization Enterprise Value (Reorg EV = Reorg EBITDA × Exit Multiple)
 *  2. Total Distributable Value (Reorg EV + Excess Cash − Admin / Professional / Exit Fees)
 *  3. Pro Forma Exit Capital Structure (Exit Debt = DIP Roll / New 1L + Exit Facilities;
 *     Implied Reorganized Equity Value = Distributable Value − Exit Debt; Exit Net Leverage + Chapter 22 Watch)
 *  4. Multi-Tranche Creditor Claim Schedule & Strict Absolute Priority Rule (APR) Waterfall:
 *     - Parses creditor classes (DIP/Admin, 1st Lien, 2nd Lien/Mezz, Senior Unsecured, GUCs, Subordinated/HoldCo, Equity)
 *     - Proves Total Allowed Claims Footing, per-tranche Cash + New Debt + New Equity = Total Recovery ($),
 *       and per-tranche Recovery % (Total Recovery ÷ Allowed Claim)
 *     - Deterministically computes strict APR waterfall allocation, identifies the exact Fulcrum Security,
 *       verifies Conservation of Value (Total Distributed === min(Total Claims, Distributable Value)),
 *       flags APR Violations / §1129(b) Gifting (junior class paid >0% while senior class <100%),
 *       flags Over-Recovery (>100.5% of Allowed Claim), and verifies Pro Forma New Equity Split (100% & $ tie-out)
 *  5. Fail-Closed Formula Error Gate (`EVAL_ERROR` / `#DIV/0!` / `#REF!` / `#VALUE!` / `#NUM!` / `#N/A`).
 */

import { parseFinancialNumber } from "./decimal.ts";
import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type RxCheckKind =
  | "RX_VALUATION_DISTRIBUTABLE"
  | "RX_EXIT_CAPITAL_STRUCTURE"
  | "RX_WATERFALL_APR"
  | "RX_NEW_EQUITY_SPLIT"
  | "RX_EVAL_ERROR";

export type RxCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface RxCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface RxAuditCheck {
  id: string;
  kind: RxCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE";
  currency: string;
  status: RxCheckStatus;
  severity: AuditSeverity;
  detail: string;
  refs: RxCellRef[];
}

export interface RxCreditorTranche {
  rank: number;
  className: string;
  allowedClaim: number;
  cashRecovery?: number;
  newDebtRecovery?: number;
  newEquityRecovery?: number;
  statedTotalRecovery?: number;
  statedRecoveryPct?: number;
  statedNewEquityPct?: number;
  aprRecoveryAmount: number;
  aprRecoveryPct: number;
  deficiencyClaim: number;
  isFulcrum: boolean;
  ref?: RxCellRef;
}

export interface RestructuringRecoveryMetrics {
  currency: string;
  reorgEbitda?: number;
  exitMultiple?: number;
  reorgEv?: number;
  excessCash?: number;
  adminExitFees?: number;
  distributableValue?: number;
  exitDebt?: number;
  exitCash?: number;
  exitNetDebt?: number;
  exitNetLeverageX?: number;
  impliedReorgEquity?: number;
  totalAllowedClaims?: number;
  totalStatedRecovery?: number;
  totalAprRecovery?: number;
  blendedRecoveryPct?: number;
  insolvencyCoveragePct?: number;
  fulcrumClassName?: string;
  fulcrumRecoveryPct?: number;
  aprViolationCount: number;
  trancheCount: number;
  rxScore: number;
  rxGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface RestructuringRecoveryReport {
  engine: "Crossfoot Chapter 11 Restructuring, Distressed Recovery Waterfall & APR Audit Engine";
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: RestructuringRecoveryMetrics;
  tranches: RxCreditorTranche[];
  checks: RxAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface RestructuringRecoveryInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface RestructuringRecoveryOptions {
  currency?: string;
  materiality?: number;
  reorgEv?: number;
  exitMultiple?: number;
  maxExitLeverageX?: number;
}

const ZERO_DEC_CCY = new Set(["JPY", "KRW", "VND", "CLP", "IDR", "HUF", "ISK", "TWD"]);
const CCY_SYMBOLS: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CNY: "¥",
  CAD: "C$",
  AUD: "A$",
  NZD: "NZ$",
  HKD: "HK$",
  SGD: "S$",
  CHF: "CHF ",
  SEK: "SEK ",
  NOK: "NOK ",
  DKK: "DKK ",
  INR: "₹",
  BRL: "R$",
  MXN: "MX$",
  KRW: "₩",
  ZAR: "R",
  PLN: "PLN ",
  AED: "AED ",
  SAR: "SAR ",
  TWD: "NT$",
};

export function formatRxMoney(value: number, currency = "USD"): string {
  if (!Number.isFinite(value)) return "—";
  const ccy = currency.toUpperCase();
  const sym = CCY_SYMBOLS[ccy] ?? `${ccy} `;
  const sign = value < 0 ? "-" : "";
  const abs = Math.abs(value);
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(ZERO_DEC_CCY.has(ccy) ? 0 : 2)}`;
}

function colToLetters(col: number): string {
  let n = col;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function cleanText(raw: string): string {
  return raw
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

function escMd(s: string): string {
  return cleanText(s)
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/\[/g, "\\[")
    .replace(/\]/g, "\\]")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function detectCurrencyFromText(text: string): string | undefined {
  if (/(?:NZ\$|\bNZD\b)/i.test(text)) return "NZD";
  if (/(?:MX\$|\bMXN\b)/i.test(text)) return "MXN";
  if (/(?:NT\$|\bTWD\b)/i.test(text)) return "TWD";
  if (/(?:HK\$|\bHKD\b)/i.test(text)) return "HKD";
  if (/(?:S\$|\bSGD\b)/i.test(text)) return "SGD";
  if (/(?:C\$|\bCAD\b)/i.test(text)) return "CAD";
  if (/(?:A\$|\bAUD\b)/i.test(text)) return "AUD";
  if (/(?:R\$|\bBRL\b)/i.test(text)) return "BRL";
  if (/(?:€|\bEUR\b)/i.test(text)) return "EUR";
  if (/(?:£|\bGBP\b)/i.test(text)) return "GBP";
  if (/(?:¥|\bJPY\b)/i.test(text) && !/\bCNY\b|\bRMB\b/i.test(text)) return "JPY";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bDKK\b/i.test(text)) return "DKK";
  if (/\bPLN\b/i.test(text)) return "PLN";
  if (/\bAED\b/i.test(text)) return "AED";
  if (/\bSAR\b/i.test(text)) return "SAR";
  if (/\bZAR\b/i.test(text)) return "ZAR";
  if (/(?:₹|\bINR\b)/i.test(text)) return "INR";
  if (/(?:₩|\bKRW\b)/i.test(text)) return "KRW";
  if (/(?:\$|\bUSD\b)/i.test(text)) return "USD";
  return undefined;
}

function detectBannerMoneyScale(text: string): number {
  const stripped = text.toLowerCase();
  const ccyPat = "(?:us\\$|c\\$|a\\$|nz\\$|mx\\$|nt\\$|hk\\$|s\\$|r\\$|€|£|¥|₹|₩|\\$|usd|eur|gbp|cad|aud|nzd|mxn|twd|hkd|sgd|chf|jpy|cny|rmb|inr|brl|krw|zar)";
  if (new RegExp(`\\b(?:in|expressed in)\\s+${ccyPat}?\\s*billions?\\b|\\(\\s*${ccyPat}\\s*(?:bn?|billions?)\\s*\\)`, "i").test(stripped)) {
    return 1e9;
  }
  if (new RegExp(`\\b(?:in|expressed in)\\s+${ccyPat}?\\s*millions?\\b|\\(\\s*${ccyPat}\\s*(?:mm?|mn|millions?)\\s*\\)`, "i").test(stripped)) {
    return 1e6;
  }
  // RT125-16: Support (EUR 000s), ($'000), (€'000), (000s), etc.
  if (
    new RegExp(
      `\\b(?:in|expressed in)\\s+${ccyPat}?\\s*thousands?\\b|\\(\\s*${ccyPat}\\s*(?:k|thousands?)\\s*\\)|\\(\\s*(?:${ccyPat}\\s*)?'?000'?s?\\s*\\)`,
      "i",
    ).test(stripped)
  ) {
    return 1e3;
  }
  return 1;
}

function isErrorCode(v: unknown): string | undefined {
  if (typeof v !== "string") return undefined;
  const s = v.trim().toUpperCase();
  if (/^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/.test(s)) return s;
  return undefined;
}

function parseRxCell(
  cell: XlsxCellModel | undefined,
  kind: "MONEY" | "PCT" | "MULTIPLE" | "INT",
  moneyScale: number,
  sheetLocale: "AUTO" | "US" | "EU",
  sheetPctDecimalMode: boolean,
  rowLabel = "",
): number | undefined {
  if (!cell) return undefined;
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (rawVal === undefined || rawVal === null || typeof rawVal === "boolean") return undefined;

  // RT125-16: Row-level scale override (e.g. "Reorg EBITDA ($ in thousands)" on a ($ in millions) sheet)
  const rowMoneyScale = rowLabel && kind === "MONEY" ? detectBannerMoneyScale(rowLabel) : 1;
  const effMoneyScale = rowMoneyScale !== 1 ? rowMoneyScale : moneyScale;

  if (typeof rawVal === "number") {
    if (!Number.isFinite(rawVal)) return undefined;
    if (kind === "PCT") {
      const fmt = (cell.numFmt ?? "").toLowerCase();
      if (cell.isPercentFmt || fmt.includes("%")) return rawVal * 100;
      if (sheetPctDecimalMode && Math.abs(rawVal) <= 2.5 && rawVal !== 0) return rawVal * 100;
      return rawVal;
    }
    if (kind === "MULTIPLE" || kind === "INT") return rawVal;
    return rawVal * effMoneyScale;
  }

  if (typeof rawVal === "string") {
    if (isErrorCode(rawVal)) return undefined;
    const s = cleanText(rawVal);
    if (!s || /^[-–—]+$/.test(s)) return undefined;
    let inner = s;
    const hadPercent = /%\s*\)?$/.test(inner);
    if (hadPercent) inner = inner.replace(/%(?=\s*\)?$)/, "").trim();
    const hadMultiple = /[x×]\s*\)?$/i.test(inner);
    if (hadMultiple) inner = inner.replace(/[x×](?=\s*\)?$)/i, "").trim();

    const ccyPrefixRe = /^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|CNY|RMB|ZAR|[$€£¥₹₩])\s*/i;
    let neg = false;
    if (inner.startsWith("-") || inner.startsWith("−")) {
      neg = !neg;
      inner = inner.slice(1).trim();
    } else if (inner.startsWith("+")) {
      inner = inner.slice(1).trim();
    }
    inner = inner.replace(ccyPrefixRe, "").trim();
    if (/^\(.*\)$/.test(inner)) {
      neg = !neg;
      inner = inner.slice(1, -1).trim();
    }
    if (inner.startsWith("-") || inner.startsWith("−")) {
      neg = !neg;
      inner = inner.slice(1).trim();
    } else if (inner.startsWith("+")) {
      inner = inner.slice(1).trim();
    }
    inner = inner.replace(ccyPrefixRe, "").trim();

    let suffixMult = 1;
    let hadExplicitSuffix = false;
    // RT125-16: Support MN alongside BN, MM, B, M, K!
    const sufMatch = inner.match(/(BN|MM|MN|[BMK])$/i);
    if (sufMatch && kind === "MONEY") {
      const suf = sufMatch[1]!.toUpperCase();
      inner = inner.slice(0, inner.length - suf.length).trim();
      hadExplicitSuffix = true;
      if (suf === "B" || suf === "BN") suffixMult = 1e9;
      else if (suf === "M" || suf === "MM" || suf === "MN") suffixMult = 1e6;
      else if (suf === "K") suffixMult = 1e3;
    }

    const pfn = parseFinancialNumber(inner, { locale: sheetLocale, bannerScale: 1n });
    if (!pfn) return undefined;
    const parsed = Number(pfn.valueMicro) / 1_000_000;
    if (!Number.isFinite(parsed)) return undefined;
    const signed = neg ? -Math.abs(parsed) : parsed;

    if (kind === "PCT") {
      if (hadPercent) return signed;
      if (sheetPctDecimalMode && Math.abs(signed) <= 2.5 && signed !== 0) return signed * 100;
      return signed;
    }
    if (kind === "MULTIPLE" || kind === "INT") return signed;
    return signed * (hadExplicitSuffix ? suffixMult : effMoneyScale);
  }

  return undefined;
}

interface RawTrancheRow {
  rowNum: number;
  className: string;
  rank: number;
  allowedClaim: number;
  cashRecovery?: number;
  newDebtRecovery?: number;
  newEquityRecovery?: number;
  statedTotalRecovery?: number;
  statedRecoveryPct?: number;
  statedNewEquityPct?: number;
  ref: RxCellRef;
  totalRecRef?: RxCellRef;
  recPctRef?: RxCellRef;
  newEqRef?: RxCellRef;
  newEqPctRef?: RxCellRef;
}

interface ParsedRxSheet {
  sheetName: string;
  currency: string;
  moneyScale: number;
  score: number;
  explicitRxSignals: number;
  hasCoreRxAnchor: boolean;
  errorRefs: Array<{ ref: RxCellRef; code: string }>;
  reorgEbitda?: { val: number; ref: RxCellRef };
  exitMultiple?: { val: number; ref: RxCellRef };
  reorgEv?: { val: number; ref: RxCellRef };
  excessCash?: { val: number; ref: RxCellRef };
  adminExitFees?: { val: number; ref: RxCellRef };
  distributableValue?: { val: number; ref: RxCellRef };
  exitDebt?: { val: number; ref: RxCellRef };
  exitCash?: { val: number; ref: RxCellRef };
  exitNetLeverageReported?: { val: number; ref: RxCellRef };
  impliedReorgEquity?: { val: number; ref: RxCellRef };
  totalAllowedClaimsReported?: { val: number; ref: RxCellRef };
  totalRecoveryReported?: { val: number; ref: RxCellRef };
  totalNewEquityRecoveryReported?: { val: number; ref: RxCellRef };
  blendedRecoveryPctReported?: { val: number; ref: RxCellRef };
  tranches: RawTrancheRow[];
}

function inferDefaultSeniorityRank(name: string, fallbackOrder: number): number {
  const s = name.toLowerCase();
  // RT125-17: Handle Priority Non-Tax (rank 1), Other Secured Claims (rank 2), Junior Lien Term Loan (rank 3) above Equity (rank 7)!
  if (/\b(?:dip|debtor[\s-]*in[\s-]*possession|admin(?:istrative)?|priority\s*(?:tax|non[\s-]*tax|claims?)|super[\s-]*priority)\b/.test(s)) return 1;
  if (/\b(?:1st\s*lien|first\s*lien|\b1l\b|senior\s*secured|other\s*secured|revolver|abl|term\s*loan\s*[ab]?)\b/.test(s) && !/\b(?:2nd|second|2l|junior)\b/.test(s)) return 2;
  if (/\b(?:2nd\s*lien|second\s*lien|\b2l\b|1\.5\s*lien|junior\s*(?:lien|secured)|mezzanine)\b/.test(s)) return 3;
  if (/\b(?:senior\s*unsecured|unsecured\s*notes?|senior\s*notes?|bonds?)\b/.test(s) && !/\b(?:subordinated|sub\b|holdco)\b/.test(s)) return 4;
  if (/\b(?:general\s*unsecured|\bguc\b|\bgucs\b|trade\s*(?:claims?|creditors?)|unsecured\s*claims?)\b/.test(s)) return 5;
  if (/\b(?:subordinated|senior\s*sub|junior\s*sub|holdco|pik\s*toggle|convertible)\b/.test(s)) return 6;
  if (/\b(?:preferred\s*equity|preferred\s*stock|common\s*equity|existing\s*equity|equity\s*interests?)\b/.test(s)) return 7;
  return 6 + Math.min(fallbackOrder, 1) * 0.5;
}

function extractSheetRx(
  sheet: XlsxSheetModel,
  forcedCurrency?: string,
  opts?: { disableBannerScale?: boolean; sourceKind?: "xlsx" | "pdf" },
): ParsedRxSheet {
  const sourceKind = opts?.sourceKind ?? "xlsx";
  const byRow = new Map<number, Map<number, XlsxCellModel>>();
  let maxRow = 0;
  let maxCol = 0;
  let euEvidence = 0;
  let usEvidence = 0;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    let rm = byRow.get(cell.row);
    if (!rm) {
      rm = new Map();
      byRow.set(cell.row, rm);
    }
    rm.set(cell.col, cell);
    const rv = cell.evaluatedValue ?? cell.cachedValue;
    if (typeof rv === "string") {
      // RT125-16: Detect 3-decimal EU numbers and bare EU multiples like "6,5x"!
      if (/\d\.\d{3},\d{1,3}\b|\b\d+,\d{1,3}\s*[%x×]/i.test(rv)) euEvidence++;
      else if (/\d,\d{3}\.\d{1,3}\b|\b\d+\.\d{1,3}\s*[%x×]/i.test(rv)) usEvidence++;
    }
  }
  const sheetLocale: "AUTO" | "US" | "EU" = euEvidence > 0 && euEvidence >= usEvidence ? "EU" : usEvidence > 0 ? "US" : "AUTO";

  // RT125-16: Scan rows 1..5 for banner scale/currency context
  let bannerText = sheet.name + " ";
  for (let r = 1; r <= Math.min(maxRow, 5); r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    for (const c of rm.values()) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") bannerText += v + " ";
    }
  }
  const currency = (forcedCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();
  const moneyScale = opts?.disableBannerScale ? 1 : detectBannerMoneyScale(bannerText);

  const out: ParsedRxSheet = {
    sheetName: sheet.name,
    currency,
    moneyScale,
    score: 0,
    explicitRxSignals: 0,
    hasCoreRxAnchor: false,
    errorRefs: [],
    tranches: [],
  };

  // Fail-closed error scan
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    const rowLbl = (() => {
      const c1 = rm.get(1);
      const v = c1?.evaluatedValue ?? c1?.cachedValue;
      return typeof v === "string" ? cleanText(v) : "";
    })();
    for (const [col, cell] of rm.entries()) {
      const code =
        isErrorCode(cell.evaluatedValue) ||
        isErrorCode(cell.cachedValue) ||
        (cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error" ? "EVAL_ERROR" : undefined);
      if (code) {
        out.errorRefs.push({
          ref: { sheet: sheet.name, address: `${colToLetters(col)}${r}`, label: rowLbl, sourceKind },
          code,
        });
      }
    }
  }

  let domainSignals = 0;
  let explicitRxSignals = 0;
  const hasRxBanner = /\b(?:chapter\s*11|ch\.?\s*11|restructuring|reorganization|distressed|recovery\s*waterfall|plan\s*of\s*reorganization|absolute\s*priority|fulcrum)\b/i.test(bannerText);
  if (hasRxBanner) {
    domainSignals += 3;
    explicitRxSignals += 2;
    out.hasCoreRxAnchor = true;
  }

  // Detect Creditor Recovery Table header row (RT125-02: never false-positive on generic Bond Portfolio "Cash Coupon" / "Face Value" tables!)
  interface WaterfallCols {
    headerRow: number;
    classCol: number;
    rankCol?: number;
    claimCol: number;
    cashCol?: number;
    newDebtCol?: number;
    newEquityCol?: number;
    totalRecCol?: number;
    recPctCol?: number;
    newEqPctCol?: number;
  }
  let wfCols: WaterfallCols | undefined;
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    let classCol: number | undefined;
    let rankCol: number | undefined;
    let claimCol: number | undefined;
    let explicitClaimHdr = false;
    let cashCol: number | undefined;
    let newDebtCol: number | undefined;
    let newEquityCol: number | undefined;
    let totalRecCol: number | undefined;
    let recPctCol: number | undefined;
    let newEqPctCol: number | undefined;
    for (const [col, cell] of [...rm.entries()].sort((a, b) => a[0] - b[0])) {
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v !== "string") continue;
      const t = cleanText(v).toLowerCase();
      if (!t) continue;
      if (!classCol && /\b(?:creditor\s*class|claim\s*class|tranche|class\s*name|priority\s*class|debt\s*tranche|security)\b/.test(t)) {
        classCol = col;
      } else if (!rankCol && /\b(?:seniority|priority\s*rank|rank|tier)\b/.test(t)) {
        rankCol = col;
      } else if (!claimCol && /\b(?:allowed\s*claim|claim\s*amount|pre[\s-]*petition\s*(?:claim|debt)|face\s*value|principal\s*claim)\b/.test(t)) {
        claimCol = col;
        if (/\b(?:allowed\s*claim|claim\s*amount|pre[\s-]*petition|principal\s*claim)\b/.test(t)) explicitClaimHdr = true;
      } else if (!cashCol && /\b(?:cash\s*(?:recovery|dist(?:ribution)?|payout)|^cash(?:\s*\(\$\))?$)\b/.test(t) && !/\b(?:coupon|interest|balance|flow|pay\b|yield|margin|excess|exit)\b/.test(t)) {
        cashCol = col;
      } else if (!newDebtCol && /\b(?:new\s*(?:1l\s*|2l\s*)?(?:debt|term\s*loan|notes?)|take[\s-]*back\s*(?:debt|notes?)|rollover\s*debt|exit\s*debt\s*recovery|reinstated\s*debt)\b/.test(t)) {
        newDebtCol = col;
      } else if (!newEqPctCol && /\b(?:new\s*equity\s*(?:%|pct\b)|reorg\s*equity\s*(?:%|pct\b)|pro\s*forma\s*ownership\s*(?:%|pct\b)|equity\s*split\s*(?:%|pct\b)|ownership\s*(?:%|pct\b))/.test(t)) {
        newEqPctCol = col;
      } else if (!newEquityCol && /\b(?:new\s*equity|reorg\s*equity|equity\s*recovery|equity\s*value)\b/.test(t) && !/%|\bpct\b/.test(t)) {
        newEquityCol = col;
      } else if (!recPctCol && /(?:\brecovery\s*(?:%|pct\b)|%\s*recovery\b|\brecovery\s*rate\b|\bimplied\s*recovery\s*(?:%|pct\b))/.test(t)) {
        recPctCol = col;
      } else if (!totalRecCol && /\b(?:total\s*recovery|total\s*dist(?:ribution)?|recovery\s*\(\$\)|implied\s*recovery)\b/.test(t) && !/%|\bpct\b/.test(t)) {
        totalRecCol = col;
      }
    }
    const hasExplicitRxCol =
      explicitClaimHdr ||
      totalRecCol !== undefined ||
      recPctCol !== undefined ||
      newEquityCol !== undefined ||
      newEqPctCol !== undefined ||
      newDebtCol !== undefined ||
      hasRxBanner;
    if (claimCol !== undefined && hasExplicitRxCol && (classCol !== undefined || totalRecCol !== undefined || recPctCol !== undefined || newEquityCol !== undefined)) {
      wfCols = {
        headerRow: r,
        classCol: classCol ?? 1,
        rankCol,
        claimCol,
        cashCol,
        newDebtCol,
        newEquityCol,
        totalRecCol,
        recPctCol,
        newEqPctCol,
      };
      domainSignals += 4;
      explicitRxSignals += 3;
      out.hasCoreRxAnchor = true;
      break;
    }
  }

  // RT125-01: Infer decimal vs whole-percent storage mode per column/sheet so unformatted whole-percent cells like `2` (2%) NEVER become `200%`!
  const inferColPctDecimalMode = (colIdx?: number): boolean => {
    if (colIdx === undefined || !wfCols) return true;
    let decVotes = 0;
    let wholeVotes = 0;
    for (let r = wfCols.headerRow + 1; r <= maxRow; r++) {
      const cell = byRow.get(r)?.get(colIdx);
      if (!cell) continue;
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof rv === "number" && Number.isFinite(rv) && rv !== 0) {
        if (cell.isPercentFmt || (cell.numFmt ?? "").includes("%")) decVotes += 3;
        else if (Math.abs(rv) > 2.5 && Math.abs(rv) <= 200) wholeVotes += 2;
        else if (Math.abs(rv) > 0 && Math.abs(rv) <= 1.0) decVotes += 1;
      }
    }
    if (wholeVotes > 0 && decVotes === 0) return false;
    return decVotes >= wholeVotes;
  };
  const recPctDecMode = inferColPctDecimalMode(wfCols?.recPctCol);
  const newEqPctDecMode = inferColPctDecimalMode(wfCols?.newEqPctCol);
  const sheetPctDecimalMode = recPctDecMode && newEqPctDecMode;

  // Extract Creditor Tranches below wfCols.headerRow until Total row or blank gap
  const wfRowNums = new Set<number>();
  if (wfCols) {
    wfRowNums.add(wfCols.headerRow);
    let blankStreak = 0;
    let trancheOrder = 0;
    for (let r = wfCols.headerRow + 1; r <= maxRow; r++) {
      const rm = byRow.get(r);
      if (!rm) {
        blankStreak++;
        if (blankStreak >= 2 && out.tranches.length > 0) break;
        continue;
      }
      const clsCell = rm.get(wfCols.classCol);
      const clsRaw = clsCell?.evaluatedValue ?? clsCell?.cachedValue;
      const clsName = typeof clsRaw === "string" ? cleanText(clsRaw) : "";
      if (!clsName) {
        blankStreak++;
        if (blankStreak >= 2 && out.tranches.length > 0) break;
        continue;
      }
      blankStreak = 0;
      const low = clsName.toLowerCase();
      if (/^(?:total|grand\s*total|sum|total\s*(?:allowed\s*)?claims?|total\s*creditor|total\s*recovery)\b/.test(low)) {
        wfRowNums.add(r);
        const totClaim = parseRxCell(rm.get(wfCols.claimCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode);
        if (totClaim !== undefined && !out.totalAllowedClaimsReported) {
          out.totalAllowedClaimsReported = {
            val: totClaim,
            ref: { sheet: sheet.name, address: `${colToLetters(wfCols.claimCol)}${r}`, label: clsName, sourceKind },
          };
        }
        if (wfCols.totalRecCol !== undefined) {
          const totRec = parseRxCell(rm.get(wfCols.totalRecCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode);
          if (totRec !== undefined && !out.totalRecoveryReported) {
            out.totalRecoveryReported = {
              val: totRec,
              ref: { sheet: sheet.name, address: `${colToLetters(wfCols.totalRecCol)}${r}`, label: clsName, sourceKind },
            };
          }
        }
        if (wfCols.newEquityCol !== undefined) {
          const totEq = parseRxCell(rm.get(wfCols.newEquityCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode);
          if (totEq !== undefined && !out.totalNewEquityRecoveryReported) {
            out.totalNewEquityRecoveryReported = {
              val: totEq,
              ref: { sheet: sheet.name, address: `${colToLetters(wfCols.newEquityCol)}${r}`, label: clsName, sourceKind },
            };
          }
        }
        if (wfCols.recPctCol !== undefined) {
          const blPct = parseRxCell(rm.get(wfCols.recPctCol), "PCT", moneyScale, sheetLocale, recPctDecMode);
          if (blPct !== undefined && !out.blendedRecoveryPctReported) {
            out.blendedRecoveryPctReported = {
              val: blPct,
              ref: { sheet: sheet.name, address: `${colToLetters(wfCols.recPctCol)}${r}`, label: clsName, sourceKind },
            };
          }
        }
        break;
      }
      const claimVal = parseRxCell(rm.get(wfCols.claimCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode);
      if (claimVal === undefined || claimVal < 0) {
        if (out.tranches.length > 0 && /\b(?:reorg|valuation|summary|notes?|exit|memo)\b/.test(low)) break;
        continue;
      }
      wfRowNums.add(r);
      trancheOrder++;
      const parsedRank =
        wfCols.rankCol !== undefined ? parseRxCell(rm.get(wfCols.rankCol), "INT", moneyScale, sheetLocale, sheetPctDecimalMode) : undefined;
      // RT125-14: Support Rank 0 (Super-Priority DIP / Admin) without overwriting!
      const rank = parsedRank !== undefined && Number.isFinite(parsedRank) && parsedRank >= 0 ? Math.round(parsedRank) : inferDefaultSeniorityRank(clsName, trancheOrder);
      const cashRec = wfCols.cashCol !== undefined ? parseRxCell(rm.get(wfCols.cashCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode) : undefined;
      const newDebtRec = wfCols.newDebtCol !== undefined ? parseRxCell(rm.get(wfCols.newDebtCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode) : undefined;
      const newEqRec = wfCols.newEquityCol !== undefined ? parseRxCell(rm.get(wfCols.newEquityCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode) : undefined;
      const totRec = wfCols.totalRecCol !== undefined ? parseRxCell(rm.get(wfCols.totalRecCol), "MONEY", moneyScale, sheetLocale, sheetPctDecimalMode) : undefined;
      const recPct = wfCols.recPctCol !== undefined ? parseRxCell(rm.get(wfCols.recPctCol), "PCT", moneyScale, sheetLocale, recPctDecMode) : undefined;
      const newEqPct = wfCols.newEqPctCol !== undefined ? parseRxCell(rm.get(wfCols.newEqPctCol), "PCT", moneyScale, sheetLocale, newEqPctDecMode) : undefined;

      out.tranches.push({
        rowNum: r,
        className: clsName,
        rank,
        allowedClaim: claimVal,
        cashRecovery: cashRec,
        newDebtRecovery: newDebtRec,
        newEquityRecovery: newEqRec,
        statedTotalRecovery: totRec,
        statedRecoveryPct: recPct,
        statedNewEquityPct: newEqPct,
        ref: { sheet: sheet.name, address: `${colToLetters(wfCols.claimCol)}${r}`, label: clsName, sourceKind },
        totalRecRef:
          wfCols.totalRecCol !== undefined
            ? { sheet: sheet.name, address: `${colToLetters(wfCols.totalRecCol)}${r}`, label: clsName, sourceKind }
            : undefined,
        recPctRef:
          wfCols.recPctCol !== undefined
            ? { sheet: sheet.name, address: `${colToLetters(wfCols.recPctCol)}${r}`, label: clsName, sourceKind }
            : undefined,
        newEqRef:
          wfCols.newEquityCol !== undefined
            ? { sheet: sheet.name, address: `${colToLetters(wfCols.newEquityCol)}${r}`, label: clsName, sourceKind }
            : undefined,
        newEqPctRef:
          wfCols.newEqPctCol !== undefined
            ? { sheet: sheet.name, address: `${colToLetters(wfCols.newEqPctCol)}${r}`, label: clsName, sourceKind }
            : undefined,
      });
    }
  }

  // RT125-15: Detect scalar case/period column headers (Midpoint / Base / Plan / Exit > Bear / Low!) instead of blindly picking Col 2!
  let preferredScalarCol: number | undefined;
  const rankScalarHeader = (txt: string): number => {
    const t = txt.trim().toLowerCase();
    if (!t || /\b(?:notes?|comments?|refs?|sources?|desc|description)\b/.test(t)) return -1;
    if (/\b(?:midpoint|base(?:\s*case)?|plan(?:\s*case)?|pro\s*forma|emergence|exit|reorg)\b/.test(t)) return 100;
    const fy = t.match(/\b(?:fy\s*)?(20\d{2})\b/);
    if (fy) return Number(fy[1]);
    if (/\b(?:bull|high|upside)\b/.test(t)) return 40;
    if (/\b(?:bear|low|downside)\b/.test(t)) return 20;
    if (/\b(?:value|amount|actual)\b/.test(t)) return 50;
    return -1;
  };
  for (let r = 1; r <= Math.min(maxRow, wfCols ? wfCols.headerRow - 1 : 6); r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    let bestCol: number | undefined;
    let bestRk = -1;
    let hits = 0;
    for (const [col, cell] of [...rm.entries()].sort((a, b) => a[0] - b[0])) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v === "string") {
        const rk = rankScalarHeader(cleanText(v));
        if (rk >= 0) {
          hits++;
          if (rk > bestRk) {
            bestRk = rk;
            bestCol = col;
          }
        }
      }
    }
    if (hits >= 2 && bestCol !== undefined) {
      preferredScalarCol = bestCol;
      break;
    }
  }

  // Extract Reorg Valuation & Exit Capital Structure key-value rows (outside the creditor waterfall rows)
  const pickScalar = (r: number, rm: Map<number, XlsxCellModel>, label: string, labelCol: number, kind: "MONEY" | "PCT" | "MULTIPLE"): { val: number; ref: RxCellRef } | undefined => {
    if (preferredScalarCol !== undefined && preferredScalarCol > labelCol) {
      const val = parseRxCell(rm.get(preferredScalarCol), kind, moneyScale, sheetLocale, sheetPctDecimalMode, label);
      if (val !== undefined) {
        return { val, ref: { sheet: sheet.name, address: `${colToLetters(preferredScalarCol)}${r}`, label, sourceKind } };
      }
    }
    for (let c = labelCol + 1; c <= Math.min(maxCol, labelCol + 5); c++) {
      const val = parseRxCell(rm.get(c), kind, moneyScale, sheetLocale, sheetPctDecimalMode, label);
      if (val !== undefined) {
        return { val, ref: { sheet: sheet.name, address: `${colToLetters(c)}${r}`, label, sourceKind } };
      }
    }
    return undefined;
  };

  for (let r = 1; r <= maxRow; r++) {
    if (wfRowNums.has(r)) continue;
    const rm = byRow.get(r);
    if (!rm) continue;
    let label = "";
    let labelCol = 1;
    for (let c = 1; c <= Math.min(maxCol, 3); c++) {
      const v = rm.get(c)?.evaluatedValue ?? rm.get(c)?.cachedValue;
      if (typeof v === "string" && !isErrorCode(v) && cleanText(v).length > 0 && !/^[\d$€£¥₹₩().,%\-+]+$/.test(cleanText(v))) {
        label = cleanText(v);
        labelCol = c;
        break;
      }
    }
    if (!label) continue;
    const low = label.toLowerCase();

    if (/\b(?:reorg(?:anized|anization)?\s*(?:adj\.?\s*)?ebitda|exit\s*(?:adj\.?\s*)?ebitda|emergence\s*(?:adj\.?\s*)?ebitda|pro\s*forma\s*(?:adj\.?\s*)?ebitda|normalized\s*ebitda)\b/i.test(low) && !/\b(?:margin|multiple|%|pct|ev\s*\/)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.reorgEbitda) {
        out.reorgEbitda = v;
        domainSignals += 2;
        if (/\b(?:reorg|emergence)\b/i.test(low)) {
          explicitRxSignals += 1;
          out.hasCoreRxAnchor = true;
        }
      }
    } else if (/\b(?:reorg(?:anization)?\s*(?:ev\s*\/\s*ebitda\s*)?multiple|exit\s*(?:ev\s*\/\s*ebitda\s*)?multiple|plan\s*valuation\s*multiple|ev\s*\/\s*reorg\s*ebitda)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MULTIPLE");
      if (v && !out.exitMultiple) {
        out.exitMultiple = v;
        domainSignals += 2;
      }
    } else if (/\b(?:reorg(?:anized|anization)?\s*(?:enterprise\s*value|\bev\b)|plan\s*enterprise\s*value|midpoint\s*reorg\s*ev|emergence\s*ev)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.reorgEv) {
        out.reorgEv = v;
        domainSignals += 3;
        explicitRxSignals += 2;
        out.hasCoreRxAnchor = true;
      }
    } else if (/\b(?:excess\s*cash|unrestricted\s*cash\s*(?:for\s*distribution|available)|cash\s*available\s*for\s*distribution)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.excessCash) {
        // RT125-11: Preserve sign on excessCash!
        out.excessCash = v;
        domainSignals += 1;
      }
    } else if (/\b(?:admin(?:istrative)?\s*(?:&|and)?\s*professional\s*fees?|restructuring\s*(?:&|and)?\s*(?:exit\s*)?fees?|professional\s*fees?|exit\s*costs?|chapter\s*11\s*fees?)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.adminExitFees) {
        out.adminExitFees = { val: Math.abs(v.val), ref: v.ref };
        domainSignals += 2;
        explicitRxSignals += 1;
      }
    } else if (/\b(?:total\s*distributable\s*value|distributable\s*(?:enterprise\s*)?value|value\s*available\s*for\s*(?:creditors|distribution))\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.distributableValue) {
        out.distributableValue = v;
        domainSignals += 3;
        explicitRxSignals += 2;
        out.hasCoreRxAnchor = true;
      }
    } else if (/\b(?:pro\s*forma\s*exit\s*debt|total\s*exit\s*debt|new\s*exit\s*(?:debt|facility)|post[\s-]*emergence\s*debt|reorganized\s*debt)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.exitDebt) {
        // RT125-11: Preserve sign on exitDebt!
        out.exitDebt = v;
        domainSignals += 2;
        explicitRxSignals += 1;
        out.hasCoreRxAnchor = true;
      }
    } else if (/\b(?:exit\s*cash|emergence\s*cash|post[\s-]*emergence\s*cash|minimum\s*operating\s*cash)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.exitCash) {
        // RT125-11: Preserve sign on exitCash!
        out.exitCash = v;
        domainSignals += 1;
      }
    } else if (/\b(?:exit\s*(?:net\s*)?leverage|pro\s*forma\s*(?:net\s*)?leverage|emergence\s*(?:net\s*)?leverage)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MULTIPLE");
      if (v && !out.exitNetLeverageReported) {
        out.exitNetLeverageReported = v;
        domainSignals += 2;
      }
    } else if (/\b(?:implied\s*reorg(?:anized)?\s*equity(?:\s*value)?|reorganized\s*equity\s*value|plan\s*equity\s*value|post[\s-]*emergence\s*equity\s*value)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.impliedReorgEquity) {
        out.impliedReorgEquity = v;
        domainSignals += 3;
        explicitRxSignals += 2;
        out.hasCoreRxAnchor = true;
      }
    } else if (/\b(?:total\s*allowed\s*claims?|total\s*pre[\s-]*petition\s*claims?)\b/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "MONEY");
      if (v && !out.totalAllowedClaimsReported) {
        out.totalAllowedClaimsReported = v;
        domainSignals += 2;
        explicitRxSignals += 1;
        out.hasCoreRxAnchor = true;
      }
    } else if (/\b(?:blended\s*recovery\s*(?:%|pct\b)|weighted\s*average\s*recovery\s*(?:%|pct\b))/i.test(low)) {
      const v = pickScalar(r, rm, label, labelCol, "PCT");
      if (v && !out.blendedRecoveryPctReported) {
        out.blendedRecoveryPctReported = v;
        domainSignals += 2;
        explicitRxSignals += 1;
        out.hasCoreRxAnchor = true;
      }
    }
  }

  out.score = domainSignals;
  out.explicitRxSignals = explicitRxSignals;
  return out;
}

function extractPdfRx(pdfDoc: PdfExtractionResult, forcedCurrency?: string): ParsedRxSheet | undefined {
  let best: ParsedRxSheet | undefined;
  for (const tbl of pdfDoc.tables) {
    const bannerText = `${tbl.title} ${tbl.bannerText ?? ""} ${tbl.headers.join(" ")}`;
    const currency = (forcedCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();
    const sheetName = `Page_${tbl.page}`;
    const cells = new Map<string, XlsxCellModel>();
    const addCell = (r: number, c: number, val: number | string) => {
      const addr = `${colToLetters(c)}${r}`;
      cells.set(addr, {
        sheet: sheetName,
        address: addr,
        row: r,
        col: c,
        rawType: typeof val === "number" ? "number" : "string",
        cachedValue: val,
        evaluatedValue: val,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
    };
    addCell(1, 1, tbl.title || "Table");
    const minCellCol = tbl.rows.reduce(
      (mn, row) => Math.min(mn, ...row.cells.map((c) => c.colIndex)),
      Number.POSITIVE_INFINITY,
    );
    // RT125-13: Handle BOTH (a) headers[0] = label col with 0-based numeric cells (colIndex=0 -> col 2!),
    // (b) headers[0] = label col with 1-based cells (colIndex=1 -> col 2!), and (c) numeric-only headers!
    const firstHdrIsLabel =
      tbl.headers.length > 0 &&
      /^(?:creditor\s*class|claim\s*class|tranche|class\s*name|priority\s*class|debt\s*tranche|security|line\s*item|metric|item|description|label)$/i.test(
        tbl.headers[0]!.trim(),
      );
    if (firstHdrIsLabel) {
      tbl.headers.forEach((h, idx) => addCell(2, idx + 1, h));
      const dataShift = minCellCol === 0 ? 2 : 1;
      tbl.rows.forEach((row, rIdx) => {
        const rNum = rIdx + 3;
        addCell(rNum, 1, row.label);
        row.cells.forEach((c) => {
          const valNum = Number(c.parsed.valueMicro) / 1_000_000;
          const textVal = c.parsed.isPercent ? `${valNum}%` : valNum;
          addCell(rNum, c.colIndex + dataShift, textVal);
        });
      });
    } else {
      addCell(2, 1, "Creditor Class");
      tbl.headers.forEach((h, idx) => addCell(2, idx + 2, h));
      tbl.rows.forEach((row, rIdx) => {
        const rNum = rIdx + 3;
        addCell(rNum, 1, row.label);
        row.cells.forEach((c) => {
          const valNum = Number(c.parsed.valueMicro) / 1_000_000;
          const textVal = c.parsed.isPercent ? `${valNum}%` : valNum;
          addCell(rNum, c.colIndex + 2, textVal);
        });
      });
    }
    const synthSheet: XlsxSheetModel = {
      name: sheetName,
      hidden: false,
      rowCount: tbl.rows.length + 2,
      colCount: Math.max(2, tbl.headers.length + 2),
      cells,
      headersByCol: new Map(),
      labelsByRow: new Map(),
    };
    const parsed = extractSheetRx(synthSheet, currency, { disableBannerScale: true, sourceKind: "pdf" });
    if (!best || parsed.score > best.score) best = parsed;
  }
  return best;
}

export function runRestructuringRecoveryAudit(
  input: RestructuringRecoveryInput,
  options?: RestructuringRecoveryOptions,
): RestructuringRecoveryReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";

  let best: ParsedRxSheet | undefined;
  if (input.xlsxModel) {
    const cands = input.xlsxModel.sheets.map((s) => extractSheetRx(s, options?.currency));
    for (const cand of cands) {
      if (!best || cand.score > best.score) best = cand;
    }
    // RT125-17: Merge split Reorg_Valuation + Recovery_Waterfall sheets if the top sheet lacks tranches or valuation!
    if (best && cands.length > 1) {
      for (const other of cands) {
        if (other === best || other.score < 2) continue;
        if (best.tranches.length === 0 && other.tranches.length > 0 && other.hasCoreRxAnchor) {
          best = {
            ...best,
            tranches: other.tranches,
            totalAllowedClaimsReported: best.totalAllowedClaimsReported ?? other.totalAllowedClaimsReported,
            totalRecoveryReported: best.totalRecoveryReported ?? other.totalRecoveryReported,
            totalNewEquityRecoveryReported: best.totalNewEquityRecoveryReported ?? other.totalNewEquityRecoveryReported,
            blendedRecoveryPctReported: best.blendedRecoveryPctReported ?? other.blendedRecoveryPctReported,
            errorRefs: [...best.errorRefs, ...other.errorRefs],
            hasCoreRxAnchor: best.hasCoreRxAnchor || other.hasCoreRxAnchor,
            explicitRxSignals: best.explicitRxSignals + other.explicitRxSignals,
            score: best.score + other.score,
          };
        } else if (best.tranches.length > 0 && !best.reorgEv && !best.distributableValue && (other.reorgEv || other.distributableValue || other.reorgEbitda)) {
          best = {
            ...best,
            reorgEbitda: best.reorgEbitda ?? other.reorgEbitda,
            exitMultiple: best.exitMultiple ?? other.exitMultiple,
            reorgEv: best.reorgEv ?? other.reorgEv,
            excessCash: best.excessCash ?? other.excessCash,
            adminExitFees: best.adminExitFees ?? other.adminExitFees,
            distributableValue: best.distributableValue ?? other.distributableValue,
            exitDebt: best.exitDebt ?? other.exitDebt,
            exitCash: best.exitCash ?? other.exitCash,
            exitNetLeverageReported: best.exitNetLeverageReported ?? other.exitNetLeverageReported,
            impliedReorgEquity: best.impliedReorgEquity ?? other.impliedReorgEquity,
            errorRefs: [...best.errorRefs, ...other.errorRefs],
            hasCoreRxAnchor: best.hasCoreRxAnchor || other.hasCoreRxAnchor,
            explicitRxSignals: best.explicitRxSignals + other.explicitRxSignals,
            score: best.score + other.score,
          };
        }
      }
    }
  }
  if ((!best || !best.hasCoreRxAnchor || best.explicitRxSignals < 2 || best.score < 3) && input.pdfDoc) {
    const pdfCand = extractPdfRx(input.pdfDoc, options?.currency);
    if (pdfCand && pdfCand.hasCoreRxAnchor && pdfCand.explicitRxSignals >= 2 && pdfCand.score >= 3) {
      best = pdfCand;
    }
  }

  const baseMetrics: RestructuringRecoveryMetrics = {
    currency: (options?.currency || best?.currency || "USD").toUpperCase(),
    aprViolationCount: 0,
    trancheCount: 0,
    rxScore: 0,
    rxGrade: "N/A",
  };

  if (!best || !best.hasCoreRxAnchor || best.explicitRxSignals < 2 || best.score < 3) {
    return {
      engine: "Crossfoot Chapter 11 Restructuring, Distressed Recovery Waterfall & APR Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      tranches: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Chapter 11 Restructuring, Reorg Valuation, or Distressed Recovery Waterfall schedule detected."],
    };
  }

  const ccy = baseMetrics.currency;
  const checks: RxAuditCheck[] = [];
  const warnings: string[] = [];
  let seq = 1;
  const nextId = () => `RX-${seq++}`;

  const localMoneyTol = (refVal: number) =>
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(Math.min(Math.abs(refVal) * 0.0025, 2_000_000), 1);
  const pctTol = 0.25;
  const multTol = 0.15;
  const maxExitLev = options?.maxExitLeverageX ?? 4.5;

  // 0. Fail-Closed Formula Error Scan
  if (best.errorRefs.length > 0) {
    const uniq = best.errorRefs.slice(0, 12);
    checks.push({
      id: nextId(),
      kind: "RX_EVAL_ERROR",
      sheetName: best.sheetName,
      category: "Formula Integrity",
      title: `Spreadsheet Formula Errors Detected on Restructuring Schedule (${best.errorRefs.length})`,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Fail-closed gate: ${uniq.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.code})`).join(", ")}.`,
      refs: uniq.map((e) => e.ref),
    });
  }

  // 1. Reorganization Enterprise Value & Total Distributable Value
  const reorgEbitda = best.reorgEbitda?.val;
  const exitMult = options?.exitMultiple !== undefined ? options.exitMultiple : best.exitMultiple?.val;
  baseMetrics.reorgEbitda = reorgEbitda;
  baseMetrics.exitMultiple = exitMult;

  // RT125-09: Flag negative / zero Reorg EBITDA (multiples-based EV invalid; asset/liquidation valuation required!)
  if (reorgEbitda !== undefined && reorgEbitda <= 0) {
    checks.push({
      id: nextId(),
      kind: "RX_VALUATION_DISTRIBUTABLE",
      sheetName: best.sheetName,
      category: "Reorg Valuation",
      title: `Non-Positive Reorg EBITDA Alert (${formatRxMoney(reorgEbitda, ccy)})`,
      expectedValue: 0,
      actualValue: reorgEbitda,
      variance: reorgEbitda,
      unit: "MONEY",
      currency: ccy,
      status: "WARNING",
      severity: "AMBER",
      detail: `Reorg EBITDA (${formatRxMoney(reorgEbitda, ccy)}) is <= 0 — EV/EBITDA multiples valuation is economically invalid; liquidation or asset-backed valuation is required.`,
      refs: [best.reorgEbitda!.ref],
    });
  }

  const computedReorgEv =
    options?.reorgEv !== undefined
      ? options.reorgEv
      : reorgEbitda !== undefined && reorgEbitda > 0 && exitMult !== undefined
        ? reorgEbitda * exitMult
        : undefined;
  const effectiveReorgEv = computedReorgEv ?? best.reorgEv?.val;
  baseMetrics.reorgEv = effectiveReorgEv;

  if (computedReorgEv !== undefined && best.reorgEv && options?.reorgEv === undefined) {
    const diff = best.reorgEv.val - computedReorgEv;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(computedReorgEv), Math.abs(best.reorgEv.val)));
    checks.push({
      id: nextId(),
      kind: "RX_VALUATION_DISTRIBUTABLE",
      sheetName: best.sheetName,
      category: "Reorg Valuation",
      title: "Reorganization Enterprise Value Proof (Reorg EBITDA × Exit Multiple)",
      expectedValue: computedReorgEv,
      actualValue: best.reorgEv.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `${formatRxMoney(reorgEbitda!, ccy)} × ${exitMult!.toFixed(2)}× = ${formatRxMoney(computedReorgEv, ccy)} vs Stated Reorg EV ${formatRxMoney(best.reorgEv.val, ccy)}.`,
      // RT125-18: Omit workbook exitMultiple.ref when options.exitMultiple overrides it!
      refs: [
        ...(best.reorgEbitda ? [best.reorgEbitda.ref] : []),
        ...(options?.exitMultiple === undefined && best.exitMultiple ? [best.exitMultiple.ref] : []),
        best.reorgEv.ref,
      ],
    });
  }

  const excessCash = best.excessCash?.val ?? 0;
  const adminFees = best.adminExitFees?.val ?? 0;
  baseMetrics.excessCash = best.excessCash?.val;
  baseMetrics.adminExitFees = best.adminExitFees?.val;

  // RT125-11: Flag negative Excess Cash
  if (best.excessCash && best.excessCash.val < 0) {
    checks.push({
      id: nextId(),
      kind: "RX_VALUATION_DISTRIBUTABLE",
      sheetName: best.sheetName,
      category: "Reorg Valuation",
      title: `Negative Excess Cash Balance (${formatRxMoney(best.excessCash.val, ccy)})`,
      expectedValue: 0,
      actualValue: best.excessCash.val,
      variance: best.excessCash.val,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Excess Cash for distribution is negative (${formatRxMoney(best.excessCash.val, ccy)}) — indicates cash deficit / funding gap rather than distributable liquidity.`,
      refs: [best.excessCash.ref],
    });
  }

  const rawDistVal =
    effectiveReorgEv !== undefined && (best.excessCash || best.adminExitFees || best.distributableValue)
      ? effectiveReorgEv + excessCash - adminFees
      : undefined;
  // RT125-09: Flag Administrative Insolvency when Reorg EV + Excess Cash < Admin/Exit Fees!
  if (rawDistVal !== undefined && rawDistVal < 0) {
    checks.push({
      id: nextId(),
      kind: "RX_VALUATION_DISTRIBUTABLE",
      sheetName: best.sheetName,
      category: "Insolvency Severity",
      title: `Administrative Insolvency Alert (Distributable Value ${formatRxMoney(rawDistVal, ccy)} < $0)`,
      expectedValue: 0,
      actualValue: rawDistVal,
      variance: rawDistVal,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Reorg EV (${formatRxMoney(effectiveReorgEv!, ccy)}) + Excess Cash (${formatRxMoney(excessCash, ccy)}) does not cover Admin & Professional Fees (${formatRxMoney(adminFees, ccy)}) — estate is administratively insolvent.`,
      refs: [...(best.adminExitFees ? [best.adminExitFees.ref] : []), ...(best.distributableValue ? [best.distributableValue.ref] : [])],
    });
  }
  const computedDistVal = rawDistVal !== undefined ? Math.max(0, rawDistVal) : undefined;
  const effectiveDistVal = computedDistVal ?? best.distributableValue?.val ?? effectiveReorgEv;
  baseMetrics.distributableValue = effectiveDistVal;

  if (computedDistVal !== undefined && best.distributableValue) {
    const diff = best.distributableValue.val - computedDistVal;
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(computedDistVal), Math.abs(best.distributableValue.val)));
    checks.push({
      id: nextId(),
      kind: "RX_VALUATION_DISTRIBUTABLE",
      sheetName: best.sheetName,
      category: "Reorg Valuation",
      title: "Total Distributable Value Bridge (Reorg EV + Excess Cash − Admin/Exit Fees)",
      expectedValue: computedDistVal,
      actualValue: best.distributableValue.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Reorg EV (${formatRxMoney(effectiveReorgEv!, ccy)}) + Excess Cash (${formatRxMoney(excessCash, ccy)}) − Fees (${formatRxMoney(adminFees, ccy)}) = ${formatRxMoney(computedDistVal, ccy)} vs Stated ${formatRxMoney(best.distributableValue.val, ccy)}.`,
      refs: [
        ...(options?.reorgEv === undefined && best.reorgEv ? [best.reorgEv.ref] : []),
        ...(best.excessCash ? [best.excessCash.ref] : []),
        ...(best.adminExitFees ? [best.adminExitFees.ref] : []),
        best.distributableValue.ref,
      ],
    });
  }

  // 2. Pro Forma Exit Capital Structure & Chapter 22 Leverage Watch
  const exitDebt = best.exitDebt?.val;
  const exitCash = best.exitCash?.val ?? 0;
  baseMetrics.exitDebt = exitDebt;
  baseMetrics.exitCash = best.exitCash?.val;

  // RT125-11: Flag negative Exit Debt or Exit Cash!
  if (best.exitDebt && best.exitDebt.val < 0) {
    checks.push({
      id: nextId(),
      kind: "RX_EXIT_CAPITAL_STRUCTURE",
      sheetName: best.sheetName,
      category: "Exit Capital Structure",
      title: `Negative Pro Forma Exit Debt (${formatRxMoney(best.exitDebt.val, ccy)})`,
      expectedValue: 0,
      actualValue: best.exitDebt.val,
      variance: best.exitDebt.val,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Pro Forma Exit Debt is negative (${formatRxMoney(best.exitDebt.val, ccy)}) — sign error on post-emergence balance sheet.`,
      refs: [best.exitDebt.ref],
    });
  }
  if (best.exitCash && best.exitCash.val < 0) {
    checks.push({
      id: nextId(),
      kind: "RX_EXIT_CAPITAL_STRUCTURE",
      sheetName: best.sheetName,
      category: "Exit Capital Structure",
      title: `Negative Exit Cash Balance (${formatRxMoney(best.exitCash.val, ccy)})`,
      expectedValue: 0,
      actualValue: best.exitCash.val,
      variance: best.exitCash.val,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Post-emergence Exit Cash is negative (${formatRxMoney(best.exitCash.val, ccy)}) — debtor cannot emerge with negative operating cash.`,
      refs: [best.exitCash.ref],
    });
  }

  // RT125-09: Flag infeasible exit capital structure when Exit Debt > Distributable Value!
  if (effectiveDistVal !== undefined && exitDebt !== undefined && exitDebt > effectiveDistVal + localMoneyTol(Math.max(exitDebt, effectiveDistVal))) {
    checks.push({
      id: nextId(),
      kind: "RX_EXIT_CAPITAL_STRUCTURE",
      sheetName: best.sheetName,
      category: "Exit Capital Structure",
      title: `Infeasible Exit Capital Structure (Exit Debt ${formatRxMoney(exitDebt, ccy)} > Distributable Value ${formatRxMoney(effectiveDistVal, ccy)})`,
      expectedValue: effectiveDistVal,
      actualValue: exitDebt,
      variance: exitDebt - effectiveDistVal,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Post-emergence Exit Debt (${formatRxMoney(exitDebt, ccy)}) exceeds Total Distributable Value (${formatRxMoney(effectiveDistVal, ccy)}) — negative implied reorganized equity violates §1129(a)(11) feasibility.`,
      refs: [best.exitDebt!.ref, ...(best.distributableValue ? [best.distributableValue.ref] : [])],
    });
  }

  const computedReorgEq =
    effectiveDistVal !== undefined && exitDebt !== undefined ? Math.max(0, effectiveDistVal - exitDebt) : undefined;
  const effectiveReorgEq = computedReorgEq ?? best.impliedReorgEquity?.val;
  baseMetrics.impliedReorgEquity = effectiveReorgEq;

  if (computedReorgEq !== undefined && best.impliedReorgEquity) {
    const diff = best.impliedReorgEquity.val - computedReorgEq;
    // RT125-18: Base tolerance on equity magnitude, not full EV/Distributable Value!
    const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(computedReorgEq), Math.abs(best.impliedReorgEquity.val)));
    checks.push({
      id: nextId(),
      kind: "RX_EXIT_CAPITAL_STRUCTURE",
      sheetName: best.sheetName,
      category: "Exit Capital Structure",
      title: "Implied Reorganized Equity Value Proof (Distributable Value − Exit Debt)",
      expectedValue: computedReorgEq,
      actualValue: best.impliedReorgEquity.val,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Distributable Value (${formatRxMoney(effectiveDistVal!, ccy)}) − Exit Debt (${formatRxMoney(exitDebt!, ccy)}) = ${formatRxMoney(computedReorgEq, ccy)} vs Stated ${formatRxMoney(best.impliedReorgEquity.val, ccy)}.`,
      refs: [
        ...(best.distributableValue ? [best.distributableValue.ref] : []),
        best.exitDebt!.ref,
        best.impliedReorgEquity.ref,
      ],
    });
  }

  if (exitDebt !== undefined && reorgEbitda !== undefined) {
    const exitNetDebt = exitDebt - exitCash;
    baseMetrics.exitNetDebt = exitNetDebt;
    if (reorgEbitda > 0) {
      const exitNetLev = exitNetDebt / reorgEbitda;
      baseMetrics.exitNetLeverageX = exitNetLev;

      if (best.exitNetLeverageReported) {
        const diff = best.exitNetLeverageReported.val - exitNetLev;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "RX_EXIT_CAPITAL_STRUCTURE",
          sheetName: best.sheetName,
          category: "Exit Capital Structure",
          title: "Pro Forma Exit Net Leverage Proof ((Exit Debt − Exit Cash) ÷ Reorg EBITDA)",
          expectedValue: exitNetLev,
          actualValue: best.exitNetLeverageReported.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `Exit Net Debt (${formatRxMoney(exitNetDebt, ccy)}) ÷ Reorg EBITDA (${formatRxMoney(reorgEbitda, ccy)}) = ${exitNetLev.toFixed(2)}× vs Reported ${best.exitNetLeverageReported.val.toFixed(2)}×.`,
          refs: [best.exitDebt!.ref, ...(best.exitCash ? [best.exitCash.ref] : []), best.reorgEbitda!.ref, best.exitNetLeverageReported.ref],
        });
      }

      if (exitNetLev > maxExitLev) {
        checks.push({
          id: nextId(),
          kind: "RX_EXIT_CAPITAL_STRUCTURE",
          sheetName: best.sheetName,
          category: "Exit Capital Structure",
          title: `Over-Levered Emergence / Chapter 22 Risk Watch (${exitNetLev.toFixed(2)}× > ${maxExitLev.toFixed(1)}×)`,
          expectedValue: maxExitLev,
          actualValue: exitNetLev,
          variance: exitNetLev - maxExitLev,
          unit: "MULTIPLE",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          detail: `Post-emergence Net Leverage (${exitNetLev.toFixed(2)}×) exceeds institutional feasibility threshold (${maxExitLev.toFixed(1)}×) — elevated Chapter 22 / §1129(a)(11) feasibility risk.`,
          refs: [best.exitDebt!.ref, best.reorgEbitda!.ref],
        });
      }
    } else if (exitNetDebt > 0) {
      // RT125-09: Positive Exit Net Debt on non-positive Reorg EBITDA is an immediate Chapter 22 Feasibility Watch!
      checks.push({
        id: nextId(),
        kind: "RX_EXIT_CAPITAL_STRUCTURE",
        sheetName: best.sheetName,
        category: "Exit Capital Structure",
        title: `Over-Levered Emergence / Chapter 22 Risk Watch (Positive Exit Debt on Non-Positive EBITDA)`,
        expectedValue: 0,
        actualValue: exitNetDebt,
        variance: exitNetDebt,
        unit: "MONEY",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `Debtor emerges with ${formatRxMoney(exitNetDebt, ccy)} of Exit Net Debt despite non-positive Reorg EBITDA (${formatRxMoney(reorgEbitda, ccy)}) — severe §1129(a)(11) / Chapter 22 feasibility risk.`,
        refs: [best.exitDebt!.ref, best.reorgEbitda!.ref],
      });
    }
  }

  // 3. Multi-Tranche Creditor Claims & Strict Absolute Priority Rule (APR) Waterfall
  const sortedRaw = [...best.tranches].sort((a, b) => a.rank - b.rank || a.rowNum - b.rowNum);
  const tranches: RxCreditorTranche[] = [];
  baseMetrics.trancheCount = sortedRaw.length;

  if (sortedRaw.length > 0) {
    const computedTotalClaims = sortedRaw.reduce((a, t) => a + t.allowedClaim, 0);
    baseMetrics.totalAllowedClaims = computedTotalClaims;

    if (best.totalAllowedClaimsReported) {
      const diff = best.totalAllowedClaimsReported.val - computedTotalClaims;
      const ok = Math.abs(diff) <= localMoneyTol(computedTotalClaims);
      checks.push({
        id: nextId(),
        kind: "RX_WATERFALL_APR",
        sheetName: best.sheetName,
        category: "Creditor Claims",
        title: "Total Allowed Creditor Claims Footing",
        expectedValue: computedTotalClaims,
        actualValue: best.totalAllowedClaimsReported.val,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Sum of ${sortedRaw.length} creditor classes = ${formatRxMoney(computedTotalClaims, ccy)} vs Stated Total Allowed Claims ${formatRxMoney(best.totalAllowedClaimsReported.val, ccy)}.`,
        refs: [...sortedRaw.map((t) => t.ref), best.totalAllowedClaimsReported.ref],
      });
    }

    // Helper: derive effective stated recovery for a tranche (Components > Stated Total > Recovery % × Allowed Claim)
    // RT125-05 + RT125-07: Works seamlessly on component-only, dollar-only, AND percentage-only tables!
    const getEffectiveStatedRec = (t: RawTrancheRow): number | undefined => {
      const hasComp = t.cashRecovery !== undefined || t.newDebtRecovery !== undefined || t.newEquityRecovery !== undefined;
      if (hasComp) return (t.cashRecovery ?? 0) + (t.newDebtRecovery ?? 0) + (t.newEquityRecovery ?? 0);
      if (t.statedTotalRecovery !== undefined) return t.statedTotalRecovery;
      if (t.statedRecoveryPct !== undefined && t.allowedClaim > 0) return (t.statedRecoveryPct / 100) * t.allowedClaim;
      return undefined;
    };
    const isResidualEquityClass = (t: RawTrancheRow): boolean =>
      t.allowedClaim === 0 &&
      (t.rank >= 7 || /\b(?:common\s*equity|existing\s*equity|preferred\s*equity|equity\s*interests?|shareholders?)\b/i.test(t.className));

    // Group by seniority rank so pari passu tranches at the same rank share pro rata!
    // RT125-10: Allocate remaining solvent-debtor residual value to Equity classes with allowedClaim === 0!
    const inferredPoolFromTranches = sortedRaw.reduce((a, t) => a + Math.max(0, getEffectiveStatedRec(t) ?? 0), 0);
    const distPool = effectiveDistVal ?? inferredPoolFromTranches;
    let remaining = Math.max(0, distPool);
    const ranks = [...new Set(sortedRaw.map((t) => t.rank))].sort((a, b) => a - b);
    const aprAllocByRow = new Map<number, number>();
    const residualEqRows: RawTrancheRow[] = [];
    for (const rk of ranks) {
      const group = sortedRaw.filter((t) => t.rank === rk);
      const claimGroup = group.filter((t) => !isResidualEquityClass(t));
      const eqGroup = group.filter((t) => isResidualEquityClass(t));
      for (const eq of eqGroup) residualEqRows.push(eq);
      const groupClaims = claimGroup.reduce((a, t) => a + t.allowedClaim, 0);
      const groupPaid = Math.min(groupClaims, remaining);
      for (const t of claimGroup) {
        const alloc = groupClaims > 0 ? (t.allowedClaim / groupClaims) * groupPaid : 0;
        aprAllocByRow.set(t.rowNum, alloc);
      }
      remaining = Math.max(0, remaining - groupPaid);
    }
    if (residualEqRows.length > 0 && remaining > 0) {
      const perEq = remaining / residualEqRows.length;
      for (const eq of residualEqRows) aprAllocByRow.set(eq.rowNum, perEq);
      remaining = 0;
    }

    let totalAprRec = 0;
    let totalStatedRec = 0;
    let statedRecCount = 0;
    let totalNewDebtRec = 0;
    let anyNewDebtRec = false;
    let totalNewEqRec = 0;
    let anyNewEqRec = false;
    let totalNewEqPct = 0;
    let anyNewEqPct = false;
    let aprVarianceFails = 0;
    let fulcrumFound: RxCreditorTranche | undefined;

    for (const t of sortedRaw) {
      const aprAmt = aprAllocByRow.get(t.rowNum) ?? 0;
      const aprPct = t.allowedClaim > 0 ? (aprAmt / t.allowedClaim) * 100 : aprAmt > 0 ? 100 : 0;
      const defClaim = Math.max(0, t.allowedClaim - aprAmt);
      const isFulcrum = t.allowedClaim > 0 && aprPct > 0.01 && aprPct < 99.99;
      totalAprRec += aprAmt;

      const hasComponents = t.cashRecovery !== undefined || t.newDebtRecovery !== undefined || t.newEquityRecovery !== undefined;
      const compSum = (t.cashRecovery ?? 0) + (t.newDebtRecovery ?? 0) + (t.newEquityRecovery ?? 0);
      const effStatedRec = getEffectiveStatedRec(t);
      if (effStatedRec !== undefined) {
        totalStatedRec += effStatedRec;
        statedRecCount++;
      }
      if (t.newDebtRecovery !== undefined) {
        totalNewDebtRec += t.newDebtRecovery;
        anyNewDebtRec = true;
      }
      if (t.newEquityRecovery !== undefined) {
        totalNewEqRec += t.newEquityRecovery;
        anyNewEqRec = true;
      }
      if (t.statedNewEquityPct !== undefined) {
        totalNewEqPct += t.statedNewEquityPct;
        anyNewEqPct = true;
      }

      const trObj: RxCreditorTranche = {
        rank: t.rank,
        className: t.className,
        allowedClaim: t.allowedClaim,
        cashRecovery: t.cashRecovery,
        newDebtRecovery: t.newDebtRecovery,
        newEquityRecovery: t.newEquityRecovery,
        statedTotalRecovery: effStatedRec,
        statedRecoveryPct: t.statedRecoveryPct,
        statedNewEquityPct: t.statedNewEquityPct,
        aprRecoveryAmount: aprAmt,
        aprRecoveryPct: aprPct,
        deficiencyClaim: defClaim,
        isFulcrum,
        ref: t.ref,
      };
      if (isFulcrum && !fulcrumFound) fulcrumFound = trObj;
      tranches.push(trObj);

      // RT125-04: Reject negative Cash / New Debt / New Equity / Total Recovery components!
      const negParts: string[] = [];
      if (t.cashRecovery !== undefined && t.cashRecovery < 0) negParts.push(`Cash ${formatRxMoney(t.cashRecovery, ccy)}`);
      if (t.newDebtRecovery !== undefined && t.newDebtRecovery < 0) negParts.push(`New Debt ${formatRxMoney(t.newDebtRecovery, ccy)}`);
      if (t.newEquityRecovery !== undefined && t.newEquityRecovery < 0) negParts.push(`New Equity ${formatRxMoney(t.newEquityRecovery, ccy)}`);
      if (t.statedTotalRecovery !== undefined && t.statedTotalRecovery < 0) negParts.push(`Total Recovery ${formatRxMoney(t.statedTotalRecovery, ccy)}`);
      if (negParts.length > 0) {
        checks.push({
          id: nextId(),
          kind: "RX_WATERFALL_APR",
          sheetName: best.sheetName,
          category: "Recovery Integrity",
          title: `${t.className} — Negative Creditor Recovery Component Detected`,
          expectedValue: 0,
          actualValue: Math.min(t.cashRecovery ?? 0, t.newDebtRecovery ?? 0, t.newEquityRecovery ?? 0, t.statedTotalRecovery ?? 0),
          variance: Math.min(t.cashRecovery ?? 0, t.newDebtRecovery ?? 0, t.newEquityRecovery ?? 0, t.statedTotalRecovery ?? 0),
          unit: "MONEY",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `${t.className} contains negative recovery entries (${negParts.join(", ")}) — creditor plan distributions cannot be negative.`,
          refs: [t.ref, ...(t.totalRecRef ? [t.totalRecRef] : [])],
        });
      }

      // Per-tranche component sum check: Cash + New Debt + New Equity === Stated Total Recovery
      if (hasComponents && t.statedTotalRecovery !== undefined) {
        const diff = t.statedTotalRecovery - compSum;
        const ok = Math.abs(diff) <= localMoneyTol(Math.max(t.allowedClaim, Math.abs(compSum)));
        checks.push({
          id: nextId(),
          kind: "RX_WATERFALL_APR",
          sheetName: best.sheetName,
          category: "Recovery Footing",
          title: `${t.className} — Recovery Components Footing (Cash + New Debt + New Equity)`,
          expectedValue: compSum,
          actualValue: t.statedTotalRecovery,
          variance: diff,
          unit: "MONEY",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${t.className}: Cash (${formatRxMoney(t.cashRecovery ?? 0, ccy)}) + New Debt (${formatRxMoney(t.newDebtRecovery ?? 0, ccy)}) + New Equity (${formatRxMoney(t.newEquityRecovery ?? 0, ccy)}) = ${formatRxMoney(compSum, ccy)} vs Stated ${formatRxMoney(t.statedTotalRecovery, ccy)}.`,
          refs: [t.ref, ...(t.totalRecRef ? [t.totalRecRef] : [])],
        });
      }

      // Per-tranche Recovery % proof (Total Recovery ÷ Allowed Claim)
      const canonicalRecAmt = hasComponents ? compSum : t.statedTotalRecovery;
      if (canonicalRecAmt !== undefined && t.allowedClaim > 0 && t.statedRecoveryPct !== undefined) {
        const compPct = (canonicalRecAmt / t.allowedClaim) * 100;
        const diff = t.statedRecoveryPct - compPct;
        const ok = Math.abs(diff) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "RX_WATERFALL_APR",
          sheetName: best.sheetName,
          category: "Recovery % Proof",
          title: `${t.className} — Implied Recovery % Proof (Recovery ÷ Allowed Claim)`,
          expectedValue: compPct,
          actualValue: t.statedRecoveryPct,
          variance: diff,
          unit: "PCT",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${t.className}: ${formatRxMoney(canonicalRecAmt, ccy)} ÷ ${formatRxMoney(t.allowedClaim, ccy)} = ${compPct.toFixed(1)}% vs Stated ${t.statedRecoveryPct.toFixed(1)}%.`,
          refs: [t.ref, ...(t.totalRecRef ? [t.totalRecRef] : []), ...(t.recPctRef ? [t.recPctRef] : [])],
        });
      }

      // RT125-03: Per-tranche New Equity % Proof (New Equity Recovery ÷ Implied Reorg Equity === Stated New Equity %)
      if (t.newEquityRecovery !== undefined && t.statedNewEquityPct !== undefined && effectiveReorgEq !== undefined && effectiveReorgEq > localMoneyTol(effectiveDistVal ?? 0)) {
        const expEqPct = (t.newEquityRecovery / effectiveReorgEq) * 100;
        const diff = t.statedNewEquityPct - expEqPct;
        const ok = Math.abs(diff) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "RX_NEW_EQUITY_SPLIT",
          sheetName: best.sheetName,
          category: "Reorg Equity Split",
          title: `${t.className} — Reorganized New Equity Ownership % Proof`,
          expectedValue: expEqPct,
          actualValue: t.statedNewEquityPct,
          variance: diff,
          unit: "PCT",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${t.className}: New Equity (${formatRxMoney(t.newEquityRecovery, ccy)}) ÷ Implied Reorg Equity (${formatRxMoney(effectiveReorgEq, ccy)}) = ${expEqPct.toFixed(2)}% vs Stated ${t.statedNewEquityPct.toFixed(2)}%.`,
          refs: [t.ref, ...(t.newEqRef ? [t.newEqRef] : []), ...(t.newEqPctRef ? [t.newEqPctRef] : [])],
        });
      }

      // Over-recovery check (>100.5% of Allowed Claim) — works for dollar AND percentage-only tables!
      if (effStatedRec !== undefined && t.allowedClaim > 0) {
        const recPctCheck = (effStatedRec / t.allowedClaim) * 100;
        if (recPctCheck > 100.5) {
          checks.push({
            id: nextId(),
            kind: "RX_WATERFALL_APR",
            sheetName: best.sheetName,
            category: "Over-Recovery Gate",
            title: `${t.className} — Over-Recovery Breach (${recPctCheck.toFixed(1)}% > 100%)`,
            expectedValue: t.allowedClaim,
            actualValue: effStatedRec,
            variance: effStatedRec - t.allowedClaim,
            unit: "MONEY",
            currency: ccy,
            status: "FAIL",
            severity: "RED",
            detail: `${t.className} receives ${formatRxMoney(effStatedRec, ccy)} (${recPctCheck.toFixed(1)}%) against Allowed Claim of ${formatRxMoney(t.allowedClaim, ccy)} — exceeds par without documented make-whole / post-petition interest.`,
            refs: [t.ref, ...(t.totalRecRef ? [t.totalRecRef] : [])],
          });
        }
      }

      // Strict APR Recovery Comparison (when Distributable Value is known and tranche has stated recovery)
      if (effectiveDistVal !== undefined && effStatedRec !== undefined && (t.allowedClaim > 0 || isResidualEquityClass(t))) {
        const diff = effStatedRec - aprAmt;
        const ok = Math.abs(diff) <= localMoneyTol(Math.max(t.allowedClaim, distPool));
        if (!ok) {
          aprVarianceFails++;
          checks.push({
            id: nextId(),
            kind: "RX_WATERFALL_APR",
            sheetName: best.sheetName,
            category: "APR Waterfall",
            title: `${t.className} — Strict APR Allocation Variance`,
            expectedValue: aprAmt,
            actualValue: effStatedRec,
            variance: diff,
            unit: "MONEY",
            currency: ccy,
            status: "FAIL",
            severity: "RED",
            detail: `Under strict §1129(b) Absolute Priority Rule (Rank ${t.rank}), ${t.className} receives ${formatRxMoney(aprAmt, ccy)} (${aprPct.toFixed(1)}%) vs Stated ${formatRxMoney(effStatedRec, ccy)}${t.allowedClaim > 0 ? ` (${((effStatedRec / t.allowedClaim) * 100).toFixed(1)}%)` : ""}.`,
            refs: [t.ref, ...(t.totalRecRef ? [t.totalRecRef] : [])],
          });
        }
      }
    }

    // RT125-03: Footing checks on Total Recovery row & Total New Equity row (when present)!
    if (best.totalRecoveryReported && statedRecCount > 0) {
      const diff = best.totalRecoveryReported.val - totalStatedRec;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(totalStatedRec), Math.abs(best.totalRecoveryReported.val)));
      if (!ok) {
        checks.push({
          id: nextId(),
          kind: "RX_WATERFALL_APR",
          sheetName: best.sheetName,
          category: "Recovery Footing",
          title: "Total Stated Recovery Column Footing (Sum of Classes === Total Row)",
          expectedValue: totalStatedRec,
          actualValue: best.totalRecoveryReported.val,
          variance: diff,
          unit: "MONEY",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `Sum of class recoveries (${formatRxMoney(totalStatedRec, ccy)}) does not match Total row (${formatRxMoney(best.totalRecoveryReported.val, ccy)}).`,
          refs: [best.totalRecoveryReported.ref],
        });
      }
    }
    if (best.totalNewEquityRecoveryReported && anyNewEqRec) {
      const diff = best.totalNewEquityRecoveryReported.val - totalNewEqRec;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(totalNewEqRec), Math.abs(best.totalNewEquityRecoveryReported.val)));
      if (!ok) {
        checks.push({
          id: nextId(),
          kind: "RX_NEW_EQUITY_SPLIT",
          sheetName: best.sheetName,
          category: "Reorg Equity Split",
          title: "Total New Equity Column Footing (Sum of Classes === Total Row)",
          expectedValue: totalNewEqRec,
          actualValue: best.totalNewEquityRecoveryReported.val,
          variance: diff,
          unit: "MONEY",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `Sum of class New Equity allocations (${formatRxMoney(totalNewEqRec, ccy)}) does not match Total row (${formatRxMoney(best.totalNewEquityRecoveryReported.val, ccy)}).`,
          refs: [best.totalNewEquityRecoveryReported.ref],
        });
      }
    }

    // RT125-04: New Debt Allocation vs Pro Forma Exit Debt Cap Check!
    if (anyNewDebtRec && exitDebt !== undefined && exitDebt >= 0) {
      const diff = totalNewDebtRec - exitDebt;
      if (diff > localMoneyTol(Math.max(exitDebt, totalNewDebtRec))) {
        checks.push({
          id: nextId(),
          kind: "RX_EXIT_CAPITAL_STRUCTURE",
          sheetName: best.sheetName,
          category: "Exit Capital Structure",
          title: `New Take-Back Debt Exceeds Pro Forma Exit Debt (${formatRxMoney(totalNewDebtRec, ccy)} > ${formatRxMoney(exitDebt, ccy)})`,
          expectedValue: exitDebt,
          actualValue: totalNewDebtRec,
          variance: diff,
          unit: "MONEY",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `Sum of New Debt distributed to creditors (${formatRxMoney(totalNewDebtRec, ccy)}) exceeds total Pro Forma Exit Debt (${formatRxMoney(exitDebt, ccy)}) by ${formatRxMoney(diff, ccy)}.`,
          refs: [best.exitDebt!.ref, ...sortedRaw.map((t) => t.ref)],
        });
      }
    }

    // RT125-05: §1129(b) Absolute Priority Rule (APR) Gifting Scan + §1123(a)(4) Pari Passu Equal Treatment Scan!
    let aprViolations = 0;
    let pariPassuViolations = 0;
    const aprTol = localMoneyTol(distPool);
    for (let i = 0; i < sortedRaw.length; i++) {
      const sen = sortedRaw[i]!;
      const senRec = getEffectiveStatedRec(sen);
      if (senRec === undefined || sen.allowedClaim <= 0) continue;
      const senShortfall = sen.allowedClaim - senRec;
      const senPct = (senRec / sen.allowedClaim) * 100;
      if (senShortfall <= aprTol) continue;

      for (let j = i + 1; j < sortedRaw.length; j++) {
        const jun = sortedRaw[j]!;
        if (jun.rank <= sen.rank) continue;
        const junRec = getEffectiveStatedRec(jun);
        if (junRec === undefined || junRec <= aprTol) continue;
        const junPct = jun.allowedClaim > 0 ? (junRec / jun.allowedClaim) * 100 : 100;
        aprViolations++;
        checks.push({
          id: nextId(),
          kind: "RX_WATERFALL_APR",
          sheetName: best.sheetName,
          category: "APR / §1129(b) Gate",
          title: `Absolute Priority Rule (APR) Violation — ${jun.className} Paid While ${sen.className} Impaired`,
          expectedValue: 0,
          actualValue: junRec,
          variance: junRec,
          unit: "MONEY",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `Junior class "${jun.className}" (Rank ${jun.rank}) receives ${formatRxMoney(junRec, ccy)} (${junPct.toFixed(1)}%) while senior class "${sen.className}" (Rank ${sen.rank}) recovers only ${senPct.toFixed(1)}% (shortfall ${formatRxMoney(senShortfall, ccy)}) — violates 11 U.S.C. §1129(b) APR absent consensual class acceptance.`,
          refs: [sen.ref, jun.ref],
        });
      }
    }
    // §1123(a)(4) Pari Passu Equal Treatment Check across classes sharing the same seniority rank!
    for (const rk of ranks) {
      const peers = sortedRaw.filter((t) => t.rank === rk && t.allowedClaim > 0 && getEffectiveStatedRec(t) !== undefined);
      if (peers.length < 2) continue;
      const pcts = peers.map((t) => ({ t, pct: ((getEffectiveStatedRec(t)!) / t.allowedClaim) * 100 }));
      const maxP = pcts.reduce((a, b) => (b.pct > a.pct ? b : a));
      const minP = pcts.reduce((a, b) => (b.pct < a.pct ? b : a));
      if (maxP.pct - minP.pct > pctTol) {
        pariPassuViolations++;
        checks.push({
          id: nextId(),
          kind: "RX_WATERFALL_APR",
          sheetName: best.sheetName,
          category: "Pari Passu / §1123(a)(4)",
          title: `Pari Passu Unequal Treatment (Rank ${rk}: ${maxP.t.className} ${maxP.pct.toFixed(1)}% vs ${minP.t.className} ${minP.pct.toFixed(1)}%)`,
          expectedValue: maxP.pct,
          actualValue: minP.pct,
          variance: minP.pct - maxP.pct,
          unit: "PCT",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `Co-ranked pari passu classes at Rank ${rk} receive materially different recoveries (${maxP.t.className}: ${maxP.pct.toFixed(1)}% vs ${minP.t.className}: ${minP.pct.toFixed(1)}%) — violates 11 U.S.C. §1123(a)(4) equal-treatment principle.`,
          refs: [maxP.t.ref, minP.t.ref],
        });
      }
    }

    baseMetrics.aprViolationCount = aprViolations + pariPassuViolations;
    if (aprViolations === 0 && pariPassuViolations === 0 && aprVarianceFails === 0 && statedRecCount >= 2) {
      checks.push({
        id: nextId(),
        kind: "RX_WATERFALL_APR",
        sheetName: best.sheetName,
        category: "APR / §1129(b) Gate",
        title: "Absolute Priority Rule (§1129(b) APR) Seniority Waterfall Compliance",
        expectedValue: 0,
        actualValue: 0,
        variance: 0,
        unit: "MONEY",
        currency: ccy,
        status: "PASS",
        severity: "GREEN",
        detail: `All ${statedRecCount} creditor classes strictly obey §1129(b) seniority & §1123(a)(4) pari passu equal-treatment rules — zero junior gifting violations detected.${fulcrumFound ? ` Fulcrum security: ${fulcrumFound.className} (${fulcrumFound.aprRecoveryPct.toFixed(1)}%).` : ""}`,
        refs: sortedRaw.map((t) => t.ref),
      });
    }

    baseMetrics.totalAprRecovery = totalAprRec;
    baseMetrics.totalStatedRecovery = statedRecCount > 0 ? totalStatedRec : undefined;
    baseMetrics.fulcrumClassName = fulcrumFound?.className;
    baseMetrics.fulcrumRecoveryPct = fulcrumFound?.aprRecoveryPct;

    if (computedTotalClaims > 0) {
      // RT125-06: Proof sheet's reported Blended Recovery % against totalStatedRec when all classes have stated recoveries!
      const statedBlendedPct = statedRecCount > 0 ? (totalStatedRec / computedTotalClaims) * 100 : undefined;
      const aprBlendedPct = (totalAprRec / computedTotalClaims) * 100;
      const blendedForProof = statedBlendedPct ?? aprBlendedPct;
      baseMetrics.blendedRecoveryPct = blendedForProof;
      if (effectiveDistVal !== undefined) {
        const covPct = (effectiveDistVal / computedTotalClaims) * 100;
        baseMetrics.insolvencyCoveragePct = covPct;
        if (covPct < 50) {
          checks.push({
            id: nextId(),
            kind: "RX_VALUATION_DISTRIBUTABLE",
            sheetName: best.sheetName,
            category: "Insolvency Severity",
            title: `Deep Insolvency Watch (Distributable Value Covers Only ${covPct.toFixed(1)}% of Claims)`,
            expectedValue: 50,
            actualValue: covPct,
            variance: covPct - 50,
            unit: "PCT",
            currency: ccy,
            status: "WARNING",
            severity: "AMBER",
            detail: `Distributable Value (${formatRxMoney(effectiveDistVal, ccy)}) covers only ${covPct.toFixed(1)}% of Total Allowed Claims (${formatRxMoney(computedTotalClaims, ccy)}) — severe value impairment across capital structure.`,
            refs: [...(best.distributableValue ? [best.distributableValue.ref] : []), sortedRaw[0]!.ref],
          });
        }
      }
      if (best.blendedRecoveryPctReported) {
        const diff = best.blendedRecoveryPctReported.val - blendedForProof;
        const ok = Math.abs(diff) <= pctTol;
        checks.push({
          id: nextId(),
          kind: "RX_WATERFALL_APR",
          sheetName: best.sheetName,
          category: "Recovery Footing",
          title: "Blended Creditor Recovery % Proof (Total Recovery ÷ Total Allowed Claims)",
          expectedValue: blendedForProof,
          actualValue: best.blendedRecoveryPctReported.val,
          variance: diff,
          unit: "PCT",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `Total Recovery (${formatRxMoney(statedRecCount > 0 ? totalStatedRec : totalAprRec, ccy)}) ÷ Total Claims (${formatRxMoney(computedTotalClaims, ccy)}) = ${blendedForProof.toFixed(1)}% vs Stated ${best.blendedRecoveryPctReported.val.toFixed(1)}%.`,
          refs: [best.blendedRecoveryPctReported.ref],
        });
      }
    }

    // Conservation of Value Proof: sum(stated recoveries) === min(Total Claims, Distributable Value) (or full Distributable Value when solvent residual Equity exists!)
    if (effectiveDistVal !== undefined && statedRecCount > 0) {
      const expectedConservation = residualEqRows.length > 0 ? effectiveDistVal : Math.min(computedTotalClaims, effectiveDistVal);
      const diff = totalStatedRec - expectedConservation;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(expectedConservation, Math.abs(totalStatedRec)));
      checks.push({
        id: nextId(),
        kind: "RX_WATERFALL_APR",
        sheetName: best.sheetName,
        category: "Conservation of Value",
        title: "Waterfall Conservation of Value Proof (Sum of Recoveries === Distributable Pool)",
        expectedValue: expectedConservation,
        actualValue: totalStatedRec,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Sum of class recoveries (${formatRxMoney(totalStatedRec, ccy)}) vs Distributable Creditor Pool (${formatRxMoney(expectedConservation, ccy)}).`,
        refs: [...(best.distributableValue ? [best.distributableValue.ref] : []), ...(best.totalRecoveryReported ? [best.totalRecoveryReported.ref] : [sortedRaw[0]!.ref])],
      });
    }

    // 4. Pro Forma New Equity Split Proofs ($ tie-out to Implied Reorg Equity + 100%/0% ownership sum)
    if (anyNewEqRec && effectiveReorgEq !== undefined) {
      const diff = totalNewEqRec - effectiveReorgEq;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(effectiveReorgEq, Math.abs(totalNewEqRec)));
      checks.push({
        id: nextId(),
        kind: "RX_NEW_EQUITY_SPLIT",
        sheetName: best.sheetName,
        category: "Reorg Equity Split",
        title: "Reorganized New Equity Allocation Proof (Sum of Class New Equity === Implied Reorg Equity)",
        expectedValue: effectiveReorgEq,
        actualValue: totalNewEqRec,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Sum of New Equity allocated to creditors (${formatRxMoney(totalNewEqRec, ccy)}) vs Implied Reorganized Equity Value (${formatRxMoney(effectiveReorgEq, ccy)}).`,
        refs: [
          ...(best.impliedReorgEquity ? [best.impliedReorgEquity.ref] : []),
          ...(best.totalNewEquityRecoveryReported ? [best.totalNewEquityRecoveryReported.ref] : []),
          ...sortedRaw.filter((t) => t.newEqRef).map((t) => t.newEqRef!),
        ],
      });
    }

    // RT125-08: When Implied Reorg Equity === 0, expect 0% total ownership (fail bogus 100%, pass clean 0%)!
    if (anyNewEqPct) {
      const zeroReorgEq = effectiveReorgEq !== undefined && effectiveReorgEq <= localMoneyTol(effectiveDistVal ?? 0);
      const expectedOwnPct = zeroReorgEq ? 0 : 100;
      const diff = totalNewEqPct - expectedOwnPct;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "RX_NEW_EQUITY_SPLIT",
        sheetName: best.sheetName,
        category: "Reorg Equity Split",
        title: zeroReorgEq
          ? "Pro Forma Reorganized Equity Ownership Footing (Zero Implied Equity === 0.0%)"
          : "Pro Forma Reorganized Equity Ownership Footing (Sum of New Equity % === 100.0%)",
        expectedValue: expectedOwnPct,
        actualValue: totalNewEqPct,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Sum of stated post-emergence equity ownership percentages = ${totalNewEqPct.toFixed(2)}% vs ${expectedOwnPct.toFixed(2)}%.`,
        refs: sortedRaw.filter((t) => t.newEqPctRef).map((t) => t.newEqPctRef!),
      });
    }
  }

  if (checks.length === 0) {
    return {
      engine: "Crossfoot Chapter 11 Restructuring, Distressed Recovery Waterfall & APR Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      tranches,
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No verifiable Chapter 11 Restructuring Valuation or Creditor Recovery Waterfall proofs could be executed."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: RestructuringRecoveryReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 22 - warningCount * 7)));
  const rxGrade: RestructuringRecoveryMetrics["rxGrade"] =
    rawScore >= 97 ? "A+" : rawScore >= 90 ? "A" : rawScore >= 80 ? "B" : rawScore >= 70 ? "C" : rawScore >= 60 ? "D" : "F";
  baseMetrics.rxScore = rawScore;
  baseMetrics.rxGrade = rxGrade;

  return {
    engine: "Crossfoot Chapter 11 Restructuring, Distressed Recovery Waterfall & APR Audit Engine",
    version: CROSSFOOT_VERSION,
    sourceName,
    evaluatedAtIso,
    overallStatus,
    metrics: baseMetrics,
    tranches,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function renderRestructuringRecoveryMarkdown(
  report: RestructuringRecoveryReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency;
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Chapter 11 Restructuring & Distressed Recovery Waterfall Audit Memo");
  lines.push("");
  lines.push(`- **Debtor / Plan Model:** ${escMd(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Plan Effective / Period:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy || engagement?.reviewer) {
    lines.push(`- **Prepared By / Reviewer:** ${escMd(engagement?.preparedBy ?? "—")} / ${escMd(engagement?.reviewer ?? "—")}`);
  }
  lines.push(`- **Restructuring Audit Score:** **${m.rxScore}/100 (Grade ${m.rxGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(
    `- **Key Metrics:** Reorg EV ${m.reorgEv !== undefined ? formatRxMoney(m.reorgEv, ccy) : "—"} · Distributable Value ${m.distributableValue !== undefined ? formatRxMoney(m.distributableValue, ccy) : "—"} · Total Claims ${m.totalAllowedClaims !== undefined ? formatRxMoney(m.totalAllowedClaims, ccy) : "—"} · Fulcrum ${m.fulcrumClassName ? `${escMd(m.fulcrumClassName)} (${m.fulcrumRecoveryPct?.toFixed(1)}%)` : "—"}`,
  );
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Restructuring Valuation, Exit Leverage & §1129(b) APR Checks");
    lines.push("| ID | Category | Check | Expected | Actual | Variance | Status | Detail |");
    lines.push("| --- | --- | --- | ---: | ---: | ---: | :---: | --- |");
    const fmt = (v: number | undefined, u: RxAuditCheck["unit"], c: string, isVar: boolean) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const cleanV = Math.abs(v) < 1e-9 ? 0 : v;
      const sgn = isVar && cleanV > 0.0049 ? "+" : "";
      if (u === "PCT") return isVar ? `${sgn}${cleanV.toFixed(2)} pp` : `${cleanV.toFixed(2)}%`;
      if (u === "MULTIPLE") return `${sgn}${cleanV.toFixed(2)}×`;
      return `${sgn}${formatRxMoney(cleanV, c)}`;
    };
    for (const c of report.checks) {
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency, false))} | ${escMd(fmt(c.variance, c.unit, c.currency, true))} | **${c.status === "WARNING" ? "WATCH" : c.status}** | ${escMd(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.tranches.length > 0) {
    lines.push("## Strict Absolute Priority Rule (APR) Creditor Recovery Waterfall");
    lines.push("| Rank | Creditor Class | Allowed Claim | APR Recovery ($) | APR % | Stated Recovery ($) | Deficiency Claim | Role |");
    lines.push("| ---: | --- | ---: | ---: | ---: | ---: | ---: | :---: |");
    for (const t of report.tranches) {
      const role = t.isFulcrum ? "**FULCRUM**" : t.aprRecoveryPct >= 99.99 ? "UNIMPAIRED" : t.aprRecoveryPct <= 0.01 ? "OUT-OF-THE-MONEY" : "IMPAIRED";
      lines.push(
        `| ${t.rank} | ${escMd(t.className)} | ${escMd(formatRxMoney(t.allowedClaim, ccy))} | ${escMd(formatRxMoney(t.aprRecoveryAmount, ccy))} | ${t.aprRecoveryPct.toFixed(1)}% | ${t.statedTotalRecovery !== undefined ? escMd(formatRxMoney(t.statedTotalRecovery, ccy)) : "—"} | ${escMd(formatRxMoney(t.deficiencyClaim, ccy))} | ${role} |`,
      );
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic Chapter 11 Restructuring & APR Recovery Waterfall verifier)._`);
  return lines.join("\n");
}
