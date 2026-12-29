/**
 * Crossfoot v5.7.0 — Institutional ASC 832 / IAS 20 Government Grants, CHIPS Act / IRA §45X & §48E
 * Transferable Tax Credits (IRC §6418) & Deferred Grant Income Audit Engine!
 *
 * Deterministic zero-upload verification of government assistance, R&D credits & clean-energy credit monetization:
 *  1. Deferred Government Grant Liability Rollforward (`ASC 832` / `IAS 20.24`):
 *     - Beg Deferred Grant Income + Grants Deferred / Received − Grant Income Recognized (P&L)
 *       − Grant Repayment / Clawback + FX / Other === End Deferred Grant Income
 *     - Consecutive-Period Opening Carryforward proof
 *  2. Government Grant Receivable Rollforward:
 *     - Beg Grant Receivable + Grants Awarded / Earned − Cash Grant Collections Received − Write-Offs + FX / Other === End Grant Receivable
 *     - Consecutive-Period Opening Carryforward proof
 *  3. Asset-Related Capital Grant Offset Proof (`IAS 20.24` Net-of-Asset Presentation):
 *     - Gross Grant-Funded Asset Cost − Capital Grant Deduction / Offset === Net Grant-Funded Asset Carrying Cost
 *  4. IRA §45X / §48E / IRC §6418 Transferable Tax Credit Monetization Proof:
 *     - Face Value of Tax Credits Sold − Cash Proceeds Received + Transfer Transaction / Broker Fees === Discount / Loss on Credit Transfer
 *     - Realization Rate Watch (`Cash Proceeds / Face Value Sold < 80%` -> AMBER low realization watch)
 *  5. Institutional QofE Earnings-Quality & Compliance Watches (AMBER):
 *     - Grant-Driven Operating Income Concentration Watch (`Grant Income Recognized / Operating Income > 20%`)
 *     - Grant Clawback / Unfulfilled Conditions Compliance Watch (`Clawback / Repayment > 0` or `Clawback Exposure / End Deferred Grant > 10%`)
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

export interface GovGrantCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type GovGrantCheckKind =
  | "GRANT_DEFERRED_ROLLFORWARD_PROOF"
  | "GRANT_RECEIVABLE_ROLLFORWARD_PROOF"
  | "GRANT_ASSET_OFFSET_PROOF"
  | "GRANT_TAX_CREDIT_TRANSFER_PROOF"
  | "GRANT_QUALITY_WATCH"
  | "GRANT_EVAL_ERROR";

export interface GovGrantAuditCheck {
  id: string;
  kind: GovGrantCheckKind;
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
  refs: GovGrantCellRef[];
}

export interface GovGrantPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  begDeferredGrant?: number;
  grantsDeferredAdded?: number;
  grantIncomeRecognized?: number;
  grantClawbackRepaid?: number;
  deferredGrantFxOther?: number;
  endDeferredGrant?: number;
  begGrantReceivable?: number;
  grantsAwardedEarned?: number;
  cashGrantCollected?: number;
  grantReceivableWriteOff?: number;
  grantReceivableFxOther?: number;
  endGrantReceivable?: number;
  grossAssetCost?: number;
  capitalGrantOffset?: number;
  netAssetCost?: number;
  taxCreditsSoldFace?: number;
  taxCreditCashProceeds?: number;
  taxCreditBrokerFees?: number;
  taxCreditTransferLoss?: number;
  operatingIncome?: number;
  clawbackExposure?: number;
  refs: GovGrantCellRef[];
}

export interface GovGrantMetrics {
  standardLabel: string;
  periodCount: number;
  hasDeferredGrant: boolean;
  hasGrantReceivable: boolean;
  hasAssetOffset: boolean;
  hasTaxCreditTransfer: boolean;
  latestEndDeferredGrant?: number;
  latestEndDeferredCurrency?: string;
  latestEndDeferredPeriod?: string;
  latestGrantIncomeRecognized?: number;
  latestGrantIncomeCurrency?: string;
  latestGrantOpIncPct?: number;
  latestCreditRealizationPct?: number;
}

export interface GovGrantAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: GovGrantMetrics;
  schedule: GovGrantPeriodSchedule[];
  checks: GovGrantAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface GovGrantAuditOptions {
  materiality?: number;
  currency?: string;
}

type GrantKey =
  | "BEG_DEF_GRANT"
  | "GRANTS_DEFERRED_ADDED"
  | "GRANT_INCOME_RECOG"
  | "GRANT_CLAWBACK_REPAID"
  | "DEF_GRANT_FX_OTHER"
  | "END_DEF_GRANT"
  | "BEG_GRANT_REC"
  | "GRANTS_AWARDED_EARNED"
  | "CASH_GRANT_COLLECTED"
  | "GRANT_REC_WRITEOFF"
  | "GRANT_REC_FX_OTHER"
  | "END_GRANT_REC"
  | "GROSS_ASSET_COST"
  | "CAP_GRANT_OFFSET"
  | "NET_ASSET_COST"
  | "TAX_CREDIT_SOLD_FACE"
  | "TAX_CREDIT_CASH_PROCEEDS"
  | "TAX_CREDIT_BROKER_FEES"
  | "TAX_CREDIT_TRANSFER_LOSS"
  | "OPERATING_INCOME"
  | "CLAWBACK_EXPOSURE";

const AUXILIARY_KEYS = new Set<GrantKey>(["OPERATING_INCOME"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  // RT47-03: Check multi-character prefixes before single-char symbols & use negative lookbehinds so US$ != SGD and CA$ != AUD!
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

function normalizeLabel(s: string): string {
  return s
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

function isGovGrantContext(text: string): boolean {
  return /\b(?:asc\s*832|ias\s*20|irc\s*§?\s*6418|§?\s*45x|§?\s*48e|ira\s+(?:clean\s+energy\s+)?(?:tax\s+)?credits?|chips\s+act|government\s+(?:grants?|assistance|subsidies)|deferred\s+(?:government\s+)?grant|grant\s+receivable|transferable\s+tax\s+credits?|rdec\b|sr&ed\b|ipcei\b)\b/i.test(
    text,
  );
}

function isIfrsContext(text: string): boolean {
  return /\b(?:ias\s*20|ifrs|rdec|ipcei)\b/i.test(text);
}

function isUsGaapContext(text: string): boolean {
  return /\b(?:asc\s*832|irc\s*§?\s*6418|§?\s*45x|§?\s*48e|ira\b|chips\s+act|us\s*gaap|u\.s\.\s*gaap)\b/i.test(text);
}

function detectRowScaleMultiplier(label: string, sheetScale: number): number {
  const local = inferScaleFromText(label);
  if (local !== 1) return local;
  return sheetScale;
}

function classifyGrantRow(rawLabel: string, activeSection?: "DEF" | "REC"): GrantKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|revenue|total\s+revenue|ebitda|net\s+income|gross\s+profit|headcount)\b/i.test(l)) {
    return null;
  }

  const lNoParen = l.replace(/\([^)]*\)/g, " ").replace(/\s+/g, " ").trim();
  if (/%|\b(?:ratio|margin|pct|percent|multiple|days|months|years|rate|yield|bps|headcount|count)\b/i.test(lNoParen)) {
    return null;
  }

  // 1. Operating Income (auxiliary denominator for Grant Concentration Watch)
  if (/^(?:operating\s+income|income\s+from\s+operations|operating\s+profit|ebit)$/i.test(lNoParen)) {
    return "OPERATING_INCOME";
  }

  // 2. Branch D: IRA §45X / §48E / IRC §6418 Transferable Tax Credit Sales
  const isTaxCreditRow = /\b(?:tax\s+credits?|45x|48e|6418|itc\b|ptc\b|credit\s+transfer)\b/i.test(l);
  if (isTaxCreditRow) {
    if (/\b(?:broker|transaction|advisory|issuance)\s+(?:fee|fees|costs?)\b/i.test(lNoParen)) {
      return "TAX_CREDIT_BROKER_FEES";
    }
    if (/\b(?:discount|loss|net\s+loss)\s+on\s+(?:sale|transfer|monetization)\b|\b(?:tax\s+credit\s+)?(?:transfer\s+)?(?:discount|loss)\b/i.test(lNoParen)) {
      return "TAX_CREDIT_TRANSFER_LOSS";
    }
    if (/\b(?:(?:net\s+)?cash\s+proceeds?|proceeds?\s+(?:received|from\s+(?:sale|transfer))|tax\s+credit\s+transfer\s+proceeds?)\b/i.test(lNoParen)) {
      return "TAX_CREDIT_CASH_PROCEEDS";
    }
    if (
      /\b(?:face\s+value|gross\s+(?:amount|value)|sale\s+of\s+transferable\s+tax\s+credits?|tax\s+credits?\s+(?:sold|transferred|monetized)|transferable\s+tax\s+credits?\s+(?:sold|transferred))\b/i.test(
        lNoParen,
      ) &&
      !/\b(?:proceeds|fee|discount|loss)\b/i.test(lNoParen)
    ) {
      return "TAX_CREDIT_SOLD_FACE";
    }
    return null;
  }

  // 3. Branch C: Asset-Related Capital Grant Offset (IAS 20.24 Net-of-Asset Presentation)
  if (
    /\b(?:gross\s+(?:grant[\s-]*funded\s+)?(?:asset|pp&e|facility|equipment|project)\s+cost|gross\s+capitalized\s+cost\s+before\s+grant)\b/i.test(
      lNoParen,
    )
  ) {
    return "GROSS_ASSET_COST";
  }
  if (
    /\b(?:capital\s+grant\s+(?:(?:asset|pp&e)\s+)?(?:deduction|offset|reduction)|grant\s+(?:deducted\s+from|offset\s+against)\s+(?:asset|pp&e|carrying\s+amount)|less:?\s*capital\s+grant\s+(?:asset\s+)?offset)\b/i.test(
      lNoParen,
    )
  ) {
    return "CAP_GRANT_OFFSET";
  }
  if (
    /\b(?:net\s+(?:grant[\s-]*funded\s+)?(?:asset|pp&e|facility|equipment|project)\s+(?:cost|carrying\s+(?:cost|amount|value))|carrying\s+cost\s+net\s+of\s+grant)\b/i.test(
      lNoParen,
    )
  ) {
    return "NET_ASSET_COST";
  }

  // 4. Clawback / Unfulfilled Conditions Compliance Exposure vs Actual Repayment
  if (/\b(?:clawback\s+exposure|unfulfilled\s+grant\s+conditions?|contingent\s+grant\s+repayment|maximum\s+clawback)\b/i.test(lNoParen)) {
    return "CLAWBACK_EXPOSURE";
  }
  if (/\b(?:grant\s+(?:repayment|repaid|clawback|forfeiture|refund)|repayment\s+of\s+(?:government\s+)?grants?)\b/i.test(lNoParen)) {
    return "GRANT_CLAWBACK_REPAID";
  }

  // 5. Branch B: Government Grant Receivable Rollforward (check BEFORE Deferred Grant!)
  if (/\bgrant\s+receivables?\b|\bgovernment\s+assistance\s+receivables?\b/i.test(lNoParen)) {
    if (/\b(?:beginning|opening|start\s+of\s+period)\b/i.test(lNoParen)) return "BEG_GRANT_REC";
    if (/\b(?:ending|closing|end\s+of\s+period)\b/i.test(lNoParen)) return "END_GRANT_REC";
    if (/\b(?:write[\s-]*off|impairment|disallowance|uncollectible)\b/i.test(lNoParen)) return "GRANT_REC_WRITEOFF";
    if (/\b(?:fx|foreign\s+currency|translation|other)\b/i.test(lNoParen)) return "GRANT_REC_FX_OTHER";
    return "END_GRANT_REC";
  }
  if (/\b(?:grants?\s+(?:awarded|earned|accrued)|new\s+(?:government\s+)?grants?\s+(?:awarded|earned))\b/i.test(lNoParen)) {
    return "GRANTS_AWARDED_EARNED";
  }
  // RT47-08: Section-aware "Cash Grants Received" / "Grants Received in Cash" (DEF -> addition, REC -> collection)!
  if (/\b(?:cash\s+grants?\s+received|grants?\s+received\s+in\s+cash)\b/i.test(lNoParen)) {
    return activeSection === "DEF" ? "GRANTS_DEFERRED_ADDED" : "CASH_GRANT_COLLECTED";
  }
  if (
    /\b(?:cash\s+grants?\s+(?:collections?|collected)|collections?\s+of\s+(?:government\s+)?grants?|grants?\s+cash\s+collections?)\b/i.test(
      lNoParen,
    )
  ) {
    return "CASH_GRANT_COLLECTED";
  }

  // 6. Branch A: Deferred Government Grant Liability Rollforward
  // RT47-02 + RT47-08: Match P&L recognition & amortization BEFORE Deferred Grant END fallback!
  if (
    /\b(?:(?:deferred\s+)?(?:government\s+)?grant\s+income\s+(?:recognized|amortized)|amortization\s+of\s+(?:deferred\s+)?(?:government\s+)?grants?|deferred\s+(?:government\s+)?grant\s+amortization|(?:government\s+)?(?:grants?|assistance)\s+recognized\s+in\s+(?:p&l|earnings|income|operating\s+(?:income|expenses?)|cost\s+of\s+(?:sales|revenue))|reduction\s+of\s+(?:r&d|research|operating|depreciation)\s+expenses?\s+(?:from|for)\s+(?:government\s+)?grants?|grant\s+offset\s+to\s+(?:depreciation|r&d|operating\s+expenses?))\b/i.test(
      lNoParen,
    )
  ) {
    return "GRANT_INCOME_RECOG";
  }
  if (/\bdeferred\s+(?:government\s+)?grants?(?:\s+(?:income|liability|liabilities|balance))?\b/i.test(lNoParen)) {
    if (/\b(?:beginning|opening|start\s+of\s+period)\b/i.test(lNoParen)) return "BEG_DEF_GRANT";
    if (/\b(?:ending|closing|end\s+of\s+period)\b/i.test(lNoParen)) return "END_DEF_GRANT";
    if (/\b(?:fx|foreign\s+currency|translation|other)\b/i.test(lNoParen)) return "DEF_GRANT_FX_OTHER";
    if (/\b(?:additions?|added|received|deferred\s+during)\b/i.test(lNoParen)) return "GRANTS_DEFERRED_ADDED";
    if (!/\b(?:recognized|amortiz\w*|reduction|offset)\b/i.test(lNoParen)) return "END_DEF_GRANT";
  }
  if (
    /\b(?:(?:government\s+)?grants?\s+(?:received|deferred|added)(?:\s+(?:and\s+deferred|during\s+(?:the\s+)?period))?|deferred\s+grant\s+additions?|capital\s+grants?\s+received)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:beginning|opening|ending|closing|recognized|amortiz\w*|repaid|clawback)\b/i.test(lNoParen)
  ) {
    return "GRANTS_DEFERRED_ADDED";
  }
  // RT47-06: Route generic "FX Translation" to active rollforward section (DEF vs REC)!
  if (/^(?:fx|foreign\s+currency)\s+translation(?:\s+adjustments?)?$/i.test(lNoParen)) {
    return activeSection === "REC" ? "GRANT_REC_FX_OTHER" : "DEF_GRANT_FX_OTHER";
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: GovGrantCellRef;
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

function emptyReport(sourceName: string, currency: string, warnings: string[]): GovGrantAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 832 / IAS 20",
      periodCount: 0,
      hasDeferredGrant: false,
      hasGrantReceivable: false,
      hasAssetOffset: false,
      hasTaxCreditTransfer: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runGovGrantsAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: GovGrantAuditOptions,
): GovGrantAuditReport {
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

  const checks: GovGrantAuditCheck[] = [];
  const schedule: GovGrantPeriodSchedule[] = [];
  const seenCurrencies = new Set<string>();
  let primaryCurrency: string | undefined;
  let primarySheetName: string | undefined;
  let hasAnyIfrs = false;
  let hasAnyGaap = false;
  let hasDeferredGrant = false;
  let hasGrantReceivable = false;
  let hasAssetOffset = false;
  let hasTaxCreditTransfer = false;
  let anySheetMatched = false;

  const pushCheck = (c: Omit<GovGrantAuditCheck, "id">) => {
    checks.push({ id: `GG-${checks.length + 1}`, ...c });
  };

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    // RT47-09: Restrict banner scan strictly to 0..headerRow (NEVER scan data rows!)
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
    const sheetContext = isGovGrantContext(bannerText);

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

    const matchedRows: Array<{ row: number; label: string; key: GrantKey }> = [];
    const distinctKeys = new Set<GrantKey>();
    let activeSection: "DEF" | "REC" | undefined;
    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      if (!lblCell) continue;
      const lbl = String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim();
      if (!lbl) continue;
      // Track section headers even if the header row itself has no numeric values
      if (/\bgrant\s+receivables?\b/i.test(lbl) && !/\bdeferred\b/i.test(lbl)) {
        activeSection = "REC";
      } else if (/\bdeferred\s+(?:government\s+)?grants?\b/i.test(lbl)) {
        activeSection = "DEF";
      }
      const key = classifyGrantRow(lbl, activeSection);
      if (key) {
        if (key === "BEG_DEF_GRANT" || key === "GRANTS_DEFERRED_ADDED" || key === "END_DEF_GRANT") activeSection = "DEF";
        else if (key === "BEG_GRANT_REC" || key === "GRANTS_AWARDED_EARNED" || key === "END_GRANT_REC") activeSection = "REC";
        matchedRows.push({ row: r, label: lbl, key });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("BEG_DEF_GRANT") ||
      distinctKeys.has("END_DEF_GRANT") ||
      distinctKeys.has("GRANT_INCOME_RECOG") ||
      distinctKeys.has("BEG_GRANT_REC") ||
      distinctKeys.has("END_GRANT_REC") ||
      distinctKeys.has("CAP_GRANT_OFFSET") ||
      distinctKeys.has("TAX_CREDIT_SOLD_FACE");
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
    const stdTag = sheetIfrs && !sheetGaap ? "IAS 20" : "ASC 832";

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * sheetScale, 1);
    const zeroCcy = fmtCurrency(0, sheetCurrency);

    const periodSnapshots: Array<{ period: string; m: Map<GrantKey, ExtractedCell>; errKeys: Set<GrantKey> }> = [];
    for (const pc of periodCols) {
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<GrantKey, ExtractedCell>();
      const errKeys = new Set<GrantKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "GRANT_EVAL_ERROR",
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
          // RT47-08: Sum multiple GRANT_INCOME_RECOG rows (e.g. Grant Income Recognized + Amortization of Deferred Grants)!
          if (mr.key === "GRANT_INCOME_RECOG") {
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

    // RT47-10: Require explicit signed/gain-loss wording OR >=2 consistent all-negative periods before flipping tcLossPolarity!
    const isNetProceedsLabel = (lbl: string) =>
      /\bnet\s+(?:cash\s+)?proceeds\b|\bnet\s+of\s+(?:broker|transaction|advisory|issuance)\s+(?:fee|fees|costs?)\b/i.test(lbl);
    let tcLossPolarity: 1 | -1 = 1;
    let tcHasPos = false;
    let tcNegCount = 0;
    let tcAllowsNegLabel = false;
    for (const snap of periodSnapshots) {
      const loss = snap.m.get("TAX_CREDIT_TRANSFER_LOSS");
      const face = snap.m.get("TAX_CREDIT_SOLD_FACE");
      const proc = snap.m.get("TAX_CREDIT_CASH_PROCEEDS");
      if (!loss || !face || !proc) continue;
      if (/\(\s*(?:loss|discount)\s*\)|gain\s*\/\s*\(?loss\)?|net\s+(?:gain|benefit)\s*\/\s*\(?loss\)?/i.test(loss.label)) {
        tcAllowsNegLabel = true;
      }
      const feesMag = isNetProceedsLabel(proc.label) ? 0 : Math.abs(snap.m.get("TAX_CREDIT_BROKER_FEES")?.value ?? 0);
      const expPos = face.value - proc.value + feesMag;
      if (expPos > moneyTol) {
        if (loss.value > moneyTol) tcHasPos = true;
        else if (loss.value < -moneyTol) tcNegCount++;
      }
    }
    if (!tcHasPos && tcNegCount > 0 && (tcNegCount >= 2 || tcAllowsNegLabel)) {
      tcLossPolarity = -1;
    }

    // RT47-10: Determine sheet-level Grant Income Recognized sign convention (so a single-period reversal doesn't flip sign!)
    let grantIncPosCount = 0;
    let grantIncNegCount = 0;
    for (const snap of periodSnapshots) {
      const inc = snap.m.get("GRANT_INCOME_RECOG");
      if (!inc) continue;
      if (inc.value > moneyTol) grantIncPosCount++;
      else if (inc.value < -moneyTol) grantIncNegCount++;
    }
    const grantIncUsesNegConvention = grantIncNegCount > 0 && grantIncPosCount === 0;

    // RT47-10: Sort temporal period snapshots chronologically for consecutive carryforward checks (supports reverse-chronological 10-K columns FY 2025 | FY 2024!)
    const chronoSnapshots = [...periodSnapshots].sort((a, b) => {
      const pa = parsePureTemporalPeriod(a.period);
      const pb = parsePureTemporalPeriod(b.period);
      if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
      return 0;
    });
    const prevDefByPeriod = new Map<string, { period: string; val: number; ref: GovGrantCellRef }>();
    const prevRecByPeriod = new Map<string, { period: string; val: number; ref: GovGrantCellRef }>();
    for (let i = 1; i < chronoSnapshots.length; i++) {
      const prev = chronoSnapshots[i - 1]!;
      const cur = chronoSnapshots[i]!;
      const pp = parsePureTemporalPeriod(prev.period);
      const cp = parsePureTemporalPeriod(cur.period);
      if (pp && cp && pp.granularity === cp.granularity && cp.seq === pp.seq + 1) {
        const pEndDef = prev.m.get("END_DEF_GRANT");
        if (pEndDef && !prev.errKeys.has("END_DEF_GRANT")) {
          prevDefByPeriod.set(cur.period, { period: prev.period, val: pEndDef.value, ref: pEndDef.ref });
        }
        const pEndRec = prev.m.get("END_GRANT_REC");
        if (pEndRec && !prev.errKeys.has("END_GRANT_REC")) {
          prevRecByPeriod.set(cur.period, { period: prev.period, val: pEndRec.value, ref: pEndRec.ref });
        }
      }
    }

    for (const { period, m, errKeys } of periodSnapshots) {
      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: GrantKey[]) => keys.some((k) => errKeys.has(k));
      const hasCoreInPeriod = Array.from(m.keys()).some((k) => !AUXILIARY_KEYS.has(k));

      const begDef = m.get("BEG_DEF_GRANT");
      const defAdd = m.get("GRANTS_DEFERRED_ADDED");
      const incRecog = m.get("GRANT_INCOME_RECOG");
      const clawback = m.get("GRANT_CLAWBACK_REPAID");
      const defFx = m.get("DEF_GRANT_FX_OTHER");
      const endDef = m.get("END_DEF_GRANT");
      const begRec = m.get("BEG_GRANT_REC");
      const awarded = m.get("GRANTS_AWARDED_EARNED");
      const cashColl = m.get("CASH_GRANT_COLLECTED");
      const recWo = m.get("GRANT_REC_WRITEOFF");
      const recFx = m.get("GRANT_REC_FX_OTHER");
      const endRec = m.get("END_GRANT_REC");
      const grossAsset = m.get("GROSS_ASSET_COST");
      const capOffset = m.get("CAP_GRANT_OFFSET");
      const netAsset = m.get("NET_ASSET_COST");
      const tcFace = m.get("TAX_CREDIT_SOLD_FACE");
      const tcProc = m.get("TAX_CREDIT_CASH_PROCEEDS");
      const tcFees = m.get("TAX_CREDIT_BROKER_FEES");
      const tcLoss = m.get("TAX_CREDIT_TRANSFER_LOSS");
      const opInc = m.get("OPERATING_INCOME");
      const clawExp = m.get("CLAWBACK_EXPOSURE");

      if (hasCoreInPeriod) {
        schedule.push({
          sheet: sheet.name,
          currency: sheetCurrency,
          period,
          periodIndex: schedule.length,
          begDeferredGrant: begDef?.value,
          grantsDeferredAdded: defAdd?.value,
          grantIncomeRecognized: incRecog?.value,
          grantClawbackRepaid: clawback?.value,
          deferredGrantFxOther: defFx?.value,
          endDeferredGrant: endDef?.value,
          begGrantReceivable: begRec?.value,
          grantsAwardedEarned: awarded?.value,
          cashGrantCollected: cashColl?.value,
          grantReceivableWriteOff: recWo?.value,
          grantReceivableFxOther: recFx?.value,
          endGrantReceivable: endRec?.value,
          grossAssetCost: grossAsset?.value,
          capitalGrantOffset: capOffset?.value,
          netAssetCost: netAsset?.value,
          taxCreditsSoldFace: tcFace?.value,
          taxCreditCashProceeds: tcProc?.value,
          taxCreditBrokerFees: tcFees?.value,
          taxCreditTransferLoss: tcLoss?.value,
          operatingIncome: opInc?.value,
          clawbackExposure: clawExp?.value,
          refs: Array.from(m.values()).map((v) => v.ref),
        });
      }

      // ── Domain-Bound Guards ──
      const checkNonNeg = (cell: ExtractedCell | undefined, key: GrantKey, kind: GovGrantCheckKind, name: string) => {
        if (!hasErr(key) && cell && cell.value < -moneyTol) {
          if (kind === "GRANT_DEFERRED_ROLLFORWARD_PROOF") hasDeferredGrant = true;
          else if (kind === "GRANT_RECEIVABLE_ROLLFORWARD_PROOF") hasGrantReceivable = true;
          else if (kind === "GRANT_ASSET_OFFSET_PROOF") hasAssetOffset = true;
          else if (kind === "GRANT_TAX_CREDIT_TRANSFER_PROOF") hasTaxCreditTransfer = true;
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

      checkNonNeg(begDef, "BEG_DEF_GRANT", "GRANT_DEFERRED_ROLLFORWARD_PROOF", "Beginning Deferred Grant Income");
      checkNonNeg(defAdd, "GRANTS_DEFERRED_ADDED", "GRANT_DEFERRED_ROLLFORWARD_PROOF", "Grants Deferred / Added");
      checkNonNeg(endDef, "END_DEF_GRANT", "GRANT_DEFERRED_ROLLFORWARD_PROOF", "Ending Deferred Grant Income");
      checkNonNeg(begRec, "BEG_GRANT_REC", "GRANT_RECEIVABLE_ROLLFORWARD_PROOF", "Beginning Grant Receivable");
      checkNonNeg(awarded, "GRANTS_AWARDED_EARNED", "GRANT_RECEIVABLE_ROLLFORWARD_PROOF", "Grants Awarded / Earned");
      checkNonNeg(endRec, "END_GRANT_REC", "GRANT_RECEIVABLE_ROLLFORWARD_PROOF", "Ending Grant Receivable");
      checkNonNeg(grossAsset, "GROSS_ASSET_COST", "GRANT_ASSET_OFFSET_PROOF", "Gross Grant-Funded Asset Cost");
      checkNonNeg(netAsset, "NET_ASSET_COST", "GRANT_ASSET_OFFSET_PROOF", "Net Grant-Funded Asset Carrying Cost");
      checkNonNeg(tcFace, "TAX_CREDIT_SOLD_FACE", "GRANT_TAX_CREDIT_TRANSFER_PROOF", "Face Value of Tax Credits Sold");
      checkNonNeg(tcProc, "TAX_CREDIT_CASH_PROCEEDS", "GRANT_TAX_CREDIT_TRANSFER_PROOF", "Tax Credit Transfer Cash Proceeds");
      checkNonNeg(clawExp, "CLAWBACK_EXPOSURE", "GRANT_DEFERRED_ROLLFORWARD_PROOF", "Grant Clawback Exposure");

      // ── CHECK 1: Deferred Government Grant Liability Rollforward ──
      if (
        !hasErr("BEG_DEF_GRANT", "GRANTS_DEFERRED_ADDED", "GRANT_INCOME_RECOG", "GRANT_CLAWBACK_REPAID", "DEF_GRANT_FX_OTHER", "END_DEF_GRANT") &&
        begDef &&
        endDef &&
        begDef.value >= 0 &&
        endDef.value >= 0 &&
        (defAdd || incRecog || clawback || defFx)
      ) {
        hasDeferredGrant = true;
        // RT47-10: Respect genuine P&L income reversals (when sheet uses positive recognition convention & a period is negative, or explicit reversal label)!
        const incEffect = incRecog
          ? grantIncUsesNegConvention && !/\breversal\b/i.test(incRecog.label)
            ? Math.abs(incRecog.value)
            : incRecog.value
          : 0;
        const expEndDef =
          begDef.value +
          (defAdd?.value ?? 0) -
          incEffect -
          Math.abs(clawback?.value ?? 0) +
          (defFx?.value ?? 0);
        const diff = Math.abs(endDef.value - expEndDef);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "GRANT_DEFERRED_ROLLFORWARD_PROOF",
          accountKey: "GRANT_DEFERRED_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Deferred Government Grant Rollforward Proof (${period})` : `${stdTag} Deferred Government Grant Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndDef,
          actualValue: endDef.value,
          formattedExpected: fmtCurrency(expEndDef, sheetCurrency),
          formattedActual: fmtCurrency(endDef.value, sheetCurrency),
          detail: ok
            ? `Beg Deferred Grant (${fmtCurrency(begDef.value, sheetCurrency)}) + Added (${fmtCurrency(defAdd?.value ?? 0, sheetCurrency)}) − Recognized (${fmtCurrency(Math.abs(incRecog?.value ?? 0), sheetCurrency)})${clawback ? ` − Clawback (${fmtCurrency(Math.abs(clawback.value), sheetCurrency)})` : ""}${defFx ? ` + FX/Other (${fmtCurrency(defFx.value, sheetCurrency)})` : ""} ties to End Deferred Grant (${fmtCurrency(endDef.value, sheetCurrency)}).`
            : `Expected Ending Deferred Grant Income ${fmtCurrency(expEndDef, sheetCurrency)}, but schedule reports ${fmtCurrency(endDef.value, sheetCurrency)}.`,
          refs: [begDef.ref, defAdd?.ref, incRecog?.ref, clawback?.ref, defFx?.ref, endDef.ref].filter(
            (x): x is GovGrantCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 2: Government Grant Receivable Rollforward ──
      if (
        !hasErr("BEG_GRANT_REC", "GRANTS_AWARDED_EARNED", "CASH_GRANT_COLLECTED", "GRANT_REC_WRITEOFF", "GRANT_REC_FX_OTHER", "END_GRANT_REC") &&
        begRec &&
        endRec &&
        begRec.value >= 0 &&
        endRec.value >= 0 &&
        (awarded || cashColl || recWo || recFx)
      ) {
        hasGrantReceivable = true;
        const expEndRec =
          begRec.value +
          (awarded?.value ?? 0) -
          Math.abs(cashColl?.value ?? 0) -
          Math.abs(recWo?.value ?? 0) +
          (recFx?.value ?? 0);
        const diff = Math.abs(endRec.value - expEndRec);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "GRANT_RECEIVABLE_ROLLFORWARD_PROOF",
          accountKey: "GRANT_REC_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `${stdTag} Government Grant Receivable Rollforward Proof (${period})` : `${stdTag} Government Grant Receivable Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndRec,
          actualValue: endRec.value,
          formattedExpected: fmtCurrency(expEndRec, sheetCurrency),
          formattedActual: fmtCurrency(endRec.value, sheetCurrency),
          detail: ok
            ? `Beg Grant Receivable (${fmtCurrency(begRec.value, sheetCurrency)}) + Awarded (${fmtCurrency(awarded?.value ?? 0, sheetCurrency)}) − Cash Collected (${fmtCurrency(Math.abs(cashColl?.value ?? 0), sheetCurrency)})${recWo ? ` − Write-Offs (${fmtCurrency(Math.abs(recWo.value), sheetCurrency)})` : ""} ties to End Receivable (${fmtCurrency(endRec.value, sheetCurrency)}).`
            : `Expected Ending Grant Receivable ${fmtCurrency(expEndRec, sheetCurrency)}, but schedule reports ${fmtCurrency(endRec.value, sheetCurrency)}.`,
          refs: [begRec.ref, awarded?.ref, cashColl?.ref, recWo?.ref, recFx?.ref, endRec.ref].filter(
            (x): x is GovGrantCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 3: Asset-Related Capital Grant Offset Proof (IAS 20.24 Net-of-Asset Presentation) ──
      // RT47-10: Evaluate GRANT_OFFSET_EXCEEDS_COST independently of netAsset >= 0!
      if (!hasErr("GROSS_ASSET_COST", "CAP_GRANT_OFFSET") && grossAsset && capOffset && grossAsset.value >= 0) {
        const offsetMag = Math.abs(capOffset.value);
        if (offsetMag > grossAsset.value + moneyTol) {
          hasAssetOffset = true;
          pushCheck({
            kind: "GRANT_ASSET_OFFSET_PROOF",
            accountKey: "GRANT_OFFSET_EXCEEDS_COST",
            sheet: sheet.name,
            period,
            title: `Capital Grant Offset Exceeds Gross Asset Cost (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: grossAsset.value,
            actualValue: offsetMag,
            formattedExpected: `<= ${fmtCurrency(grossAsset.value, sheetCurrency)}`,
            formattedActual: fmtCurrency(offsetMag, sheetCurrency),
            detail: `Capital Grant Offset (${fmtCurrency(offsetMag, sheetCurrency)}) exceeds Gross Asset Cost (${fmtCurrency(grossAsset.value, sheetCurrency)}) — carrying amount cannot be reduced below zero.`,
            refs: [capOffset.ref, grossAsset.ref],
          });
        } else if (!hasErr("NET_ASSET_COST") && netAsset && netAsset.value >= 0) {
          hasAssetOffset = true;
          const expNet = grossAsset.value - offsetMag;
          const diff = Math.abs(netAsset.value - expNet);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "GRANT_ASSET_OFFSET_PROOF",
            accountKey: "GRANT_ASSET_OFFSET",
            sheet: sheet.name,
            period,
            title: ok ? `${stdTag} Net-of-Grant Asset Carrying Cost Proof (${period})` : `${stdTag} Net-of-Grant Asset Carrying Cost Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expNet,
            actualValue: netAsset.value,
            formattedExpected: fmtCurrency(expNet, sheetCurrency),
            formattedActual: fmtCurrency(netAsset.value, sheetCurrency),
            detail: ok
              ? `Gross Asset Cost (${fmtCurrency(grossAsset.value, sheetCurrency)}) − Capital Grant Offset (${fmtCurrency(offsetMag, sheetCurrency)}) ties to Net Carrying Cost (${fmtCurrency(netAsset.value, sheetCurrency)}).`
              : `Expected Net Asset Carrying Cost ${fmtCurrency(expNet, sheetCurrency)}, but schedule reports ${fmtCurrency(netAsset.value, sheetCurrency)}.`,
            refs: [grossAsset.ref, capOffset.ref, netAsset.ref],
          });
        }
      }

      // ── CHECK 4: IRA §45X / §48E / IRC §6418 Transferable Tax Credit Sale Proof ──
      if (!hasErr("TAX_CREDIT_SOLD_FACE", "TAX_CREDIT_CASH_PROCEEDS") && tcFace && tcProc && tcFace.value >= 0 && tcProc.value > tcFace.value + moneyTol) {
        hasTaxCreditTransfer = true;
        pushCheck({
          kind: "GRANT_TAX_CREDIT_TRANSFER_PROOF",
          accountKey: "TAX_CREDIT_PROCEEDS_EXCEEDS_FACE",
          sheet: sheet.name,
          period,
          title: `IRC §6418 Tax Credit Proceeds Exceed Face Value Sold (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: tcFace.value,
          actualValue: tcProc.value,
          formattedExpected: `<= ${fmtCurrency(tcFace.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(tcProc.value, sheetCurrency),
          detail: `Cash Proceeds (${fmtCurrency(tcProc.value, sheetCurrency)}) exceed Face Value of Tax Credits Sold (${fmtCurrency(tcFace.value, sheetCurrency)}).`,
          refs: [tcProc.ref, tcFace.ref],
        });
      }
      // RT47-10: Guard unbounded broker/transaction fees > face value of credits sold!
      if (!hasErr("TAX_CREDIT_SOLD_FACE", "TAX_CREDIT_BROKER_FEES") && tcFace && tcFees && tcFace.value >= 0 && Math.abs(tcFees.value) > tcFace.value + moneyTol) {
        hasTaxCreditTransfer = true;
        const feesMag = Math.abs(tcFees.value);
        pushCheck({
          kind: "GRANT_TAX_CREDIT_TRANSFER_PROOF",
          accountKey: "TAX_CREDIT_FEES_EXCEED_FACE",
          sheet: sheet.name,
          period,
          title: `IRC §6418 Broker Fees Exceed Face Value of Credits Sold (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: tcFace.value,
          actualValue: feesMag,
          formattedExpected: `<= ${fmtCurrency(tcFace.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(feesMag, sheetCurrency),
          detail: `Tax Credit Transfer Fees (${fmtCurrency(feesMag, sheetCurrency)}) exceed Face Value of Tax Credits Sold (${fmtCurrency(tcFace.value, sheetCurrency)}).`,
          refs: [tcFees.ref, tcFace.ref],
        });
      }
      if (
        !hasErr("TAX_CREDIT_SOLD_FACE", "TAX_CREDIT_CASH_PROCEEDS", "TAX_CREDIT_BROKER_FEES", "TAX_CREDIT_TRANSFER_LOSS") &&
        tcFace &&
        tcProc &&
        tcLoss &&
        tcFace.value >= 0 &&
        tcProc.value >= 0
      ) {
        hasTaxCreditTransfer = true;
        // RT47-05: Do NOT double-count broker fees when proceeds row is explicitly Net Cash Proceeds!
        const netProceeds = isNetProceedsLabel(tcProc.label);
        const feesMag = netProceeds ? 0 : Math.abs(tcFees?.value ?? 0);
        const expLossPos = tcFace.value - tcProc.value + feesMag;
        const expLossSigned = tcLossPolarity * expLossPos;
        const diff = Math.abs(tcLoss.value - expLossSigned);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "GRANT_TAX_CREDIT_TRANSFER_PROOF",
          accountKey: "TAX_CREDIT_TRANSFER_LOSS",
          sheet: sheet.name,
          period,
          title: ok ? `IRC §6418 Tax Credit Transfer Discount / Loss Proof (${period})` : `IRC §6418 Tax Credit Transfer Discount / Loss Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expLossSigned,
          actualValue: tcLoss.value,
          formattedExpected: fmtCurrency(expLossSigned, sheetCurrency),
          formattedActual: fmtCurrency(tcLoss.value, sheetCurrency),
          detail: ok
            ? `Face Value Sold (${fmtCurrency(tcFace.value, sheetCurrency)}) − ${netProceeds ? "Net " : ""}Cash Proceeds (${fmtCurrency(tcProc.value, sheetCurrency)})${!netProceeds && tcFees ? ` + Broker Fees (${fmtCurrency(feesMag, sheetCurrency)})` : ""} ties to Transfer Loss (${fmtCurrency(tcLoss.value, sheetCurrency)}).`
            : `Expected Transfer Discount / Loss ${fmtCurrency(expLossSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(tcLoss.value, sheetCurrency)}.`,
          refs: [tcFace.ref, tcProc.ref, !netProceeds ? tcFees?.ref : undefined, tcLoss.ref].filter((x): x is GovGrantCellRef => Boolean(x)),
        });
      }

      // ── CHECK 5: Consecutive-Period Opening Carryforward Proofs (RT47-10 chronological lookup!) ──
      const prevDef = prevDefByPeriod.get(period);
      if (prevDef && begDef && !hasErr("BEG_DEF_GRANT")) {
        hasDeferredGrant = true;
        const diff = Math.abs(begDef.value - prevDef.val);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "GRANT_DEFERRED_ROLLFORWARD_PROOF",
          accountKey: "GRANT_DEF_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok
            ? `Deferred Grant Income Carryforward Proof (${prevDef.period} -> ${period})`
            : `Deferred Grant Income Carryforward Break (${prevDef.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevDef.val,
          actualValue: begDef.value,
          formattedExpected: fmtCurrency(prevDef.val, sheetCurrency),
          formattedActual: fmtCurrency(begDef.value, sheetCurrency),
          detail: ok
            ? `Beginning Deferred Grant Income (${fmtCurrency(begDef.value, sheetCurrency)}) ties to prior Ending balance (${prevDef.period}).`
            : `Beginning Deferred Grant Income (${fmtCurrency(begDef.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevDef.val, sheetCurrency)}).`,
          refs: [prevDef.ref, begDef.ref],
        });
      }
      const prevRec = prevRecByPeriod.get(period);
      if (prevRec && begRec && !hasErr("BEG_GRANT_REC")) {
        hasGrantReceivable = true;
        const diff = Math.abs(begRec.value - prevRec.val);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "GRANT_RECEIVABLE_ROLLFORWARD_PROOF",
          accountKey: "GRANT_REC_CARRYFORWARD",
          sheet: sheet.name,
          period,
          title: ok
            ? `Grant Receivable Carryforward Proof (${prevRec.period} -> ${period})`
            : `Grant Receivable Carryforward Break (${prevRec.period} -> ${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevRec.val,
          actualValue: begRec.value,
          formattedExpected: fmtCurrency(prevRec.val, sheetCurrency),
          formattedActual: fmtCurrency(begRec.value, sheetCurrency),
          detail: ok
            ? `Beginning Grant Receivable (${fmtCurrency(begRec.value, sheetCurrency)}) ties to prior Ending balance (${prevRec.period}).`
            : `Beginning Grant Receivable (${fmtCurrency(begRec.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prevRec.val, sheetCurrency)}).`,
          refs: [prevRec.ref, begRec.ref],
        });
      }

      // ── CHECK 6: Institutional QofE & Compliance Watches (AMBER) ──
      // 6A. Grant-Driven Operating Income Concentration (>20%)
      if (!hasErr("GRANT_INCOME_RECOG", "OPERATING_INCOME") && incRecog && opInc && opInc.value > moneyTol && Math.abs(incRecog.value) > moneyTol) {
        const share = Math.abs(incRecog.value) / opInc.value;
        if (share > 0.20) {
          hasDeferredGrant = true;
          pushCheck({
            kind: "GRANT_QUALITY_WATCH",
            accountKey: "GRANT_OPINC_CONCENTRATION_WATCH",
            sheet: sheet.name,
            period,
            title: `High Government Grant Operating Income Concentration Watch (${fmtPct(share)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.20,
            actualValue: share,
            formattedExpected: "<= 20.00%",
            formattedActual: fmtPct(share),
            detail: `Recognized Grant Income (${fmtCurrency(Math.abs(incRecog.value), sheetCurrency)}) represents ${fmtPct(share)} of Operating Income (${fmtCurrency(opInc.value, sheetCurrency)}) — normalize standalone recurring EBITDA/EBIT excluding government subsidies.`,
            refs: [incRecog.ref, opInc.ref],
          });
        }
      }

      // 6B. Low Tax Credit Transfer Realization Watch (<80% cents on the dollar)
      if (!hasErr("TAX_CREDIT_SOLD_FACE", "TAX_CREDIT_CASH_PROCEEDS") && tcFace && tcProc && tcFace.value > moneyTol && tcProc.value >= 0 && tcProc.value <= tcFace.value + moneyTol) {
        const realRate = tcProc.value / tcFace.value;
        if (realRate < 0.80) {
          hasTaxCreditTransfer = true;
          pushCheck({
            kind: "GRANT_QUALITY_WATCH",
            accountKey: "TAX_CREDIT_REALIZATION_WATCH",
            sheet: sheet.name,
            period,
            title: `Low Tax Credit Transfer Realization Rate Watch (${fmtPct(realRate)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.80,
            actualValue: realRate,
            formattedExpected: ">= 80.00%",
            formattedActual: fmtPct(realRate),
            detail: `IRC §6418 cash realization (${fmtPct(realRate)}: ${fmtCurrency(tcProc.value, sheetCurrency)} on ${fmtCurrency(tcFace.value, sheetCurrency)} face) is below 80% market floor — inspect recapture insurance, indemnification costs, or distress discounting.`,
            refs: [tcProc.ref, tcFace.ref],
          });
        }
      }

      // 6C. Clawback / Non-Compliance Exposure Watch (RT47-04: Independent checks so massive exposure is NEVER swallowed by a small repayment!)
      if (!hasErr("GRANT_CLAWBACK_REPAID") && clawback && Math.abs(clawback.value) > moneyTol) {
        hasDeferredGrant = true;
        pushCheck({
          kind: "GRANT_QUALITY_WATCH",
          accountKey: "GRANT_CLAWBACK_EVENT_WATCH",
          sheet: sheet.name,
          period,
          title: `Government Grant Clawback / Repayment Event Watch (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0,
          actualValue: Math.abs(clawback.value),
          formattedExpected: zeroCcy,
          formattedActual: fmtCurrency(Math.abs(clawback.value), sheetCurrency),
          detail: `Grant clawback / repayment of ${fmtCurrency(Math.abs(clawback.value), sheetCurrency)} occurred — review ASC 832-10-50-4(c) / IAS 20.32 compliance commitments and remaining unfulfilled conditions.`,
          refs: [clawback.ref],
        });
      }
      if (!hasErr("CLAWBACK_EXPOSURE", "END_DEF_GRANT") && clawExp && endDef && endDef.value > moneyTol && clawExp.value > 0.10 * endDef.value) {
        hasDeferredGrant = true;
        const ratio = clawExp.value / endDef.value;
        pushCheck({
          kind: "GRANT_QUALITY_WATCH",
          accountKey: "GRANT_CLAWBACK_EXPOSURE_WATCH",
          sheet: sheet.name,
          period,
          title: `Elevated Grant Clawback Exposure Watch (${fmtPct(ratio)}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0.10,
          actualValue: ratio,
          formattedExpected: "<= 10.00%",
          formattedActual: fmtPct(ratio),
          detail: `Unfulfilled grant clawback exposure (${fmtCurrency(clawExp.value, sheetCurrency)}) is ${fmtPct(ratio)} of Ending Deferred Grant Income (${fmtCurrency(endDef.value, sheetCurrency)}).`,
          refs: [clawExp.ref, endDef.ref],
        });
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across government grant / tax credit schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IAS 20"
      : hasTaxCreditTransfer && (hasDeferredGrant || hasGrantReceivable || hasAssetOffset)
        ? "ASC 832 / IRC §6418"
        : hasTaxCreditTransfer
          ? "IRC §6418 / IRA"
          : "ASC 832";

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: GovGrantAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedSched = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    return a.periodIndex - b.periodIndex;
  });
  const primaryRev = [...sortedSched.filter((s) => s.sheet === primarySheetName)].reverse();
  const allRev = [...sortedSched].reverse();
  const pick = <T,>(fn: (s: GovGrantPeriodSchedule) => T | undefined): { item: GovGrantPeriodSchedule; val: T } | undefined => {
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

  const latestDef = pick((s) => (s.endDeferredGrant !== undefined && s.endDeferredGrant >= 0 ? s.endDeferredGrant : undefined));
  const latestInc = pick((s) => (s.grantIncomeRecognized !== undefined ? Math.abs(s.grantIncomeRecognized) : undefined));
  const latestOpPct = pick((s) =>
    s.grantIncomeRecognized !== undefined && s.operatingIncome !== undefined && s.operatingIncome > 0
      ? Math.abs(s.grantIncomeRecognized) / s.operatingIncome
      : undefined,
  );
  const latestReal = pick((s) =>
    s.taxCreditCashProceeds !== undefined && s.taxCreditCashProceeds >= 0 && s.taxCreditsSoldFace !== undefined && s.taxCreditsSoldFace > 0
      ? s.taxCreditCashProceeds / s.taxCreditsSoldFace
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
      hasDeferredGrant,
      hasGrantReceivable,
      hasAssetOffset,
      hasTaxCreditTransfer,
      latestEndDeferredGrant: latestDef?.val,
      latestEndDeferredCurrency: latestDef?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEndDeferredPeriod: latestDef?.item.period,
      latestGrantIncomeRecognized: latestInc?.val,
      latestGrantIncomeCurrency: latestInc?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestGrantOpIncPct: latestOpPct?.val,
      latestCreditRealizationPct: latestReal?.val,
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

export function buildGovGrantsAuditMemoMarkdown(
  report: GovGrantAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 832 / IAS 20 Government Grants & IRA Transferable Tax Credits Audit Memo");
  lines.push("");
  lines.push(`- **Client / Source:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestEndDeferredGrant !== undefined) {
    lines.push(
      `- **Ending Deferred Grant Income:** ${fmtCurrency(report.metrics.latestEndDeferredGrant, report.metrics.latestEndDeferredCurrency ?? report.currency)}${report.metrics.latestEndDeferredPeriod ? ` (${mdCell(report.metrics.latestEndDeferredPeriod)})` : ""}`,
    );
  }
  if (report.metrics.latestGrantIncomeRecognized !== undefined) {
    lines.push(
      `- **Grant Income Recognized (P&L):** ${fmtCurrency(report.metrics.latestGrantIncomeRecognized, report.metrics.latestGrantIncomeCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestGrantOpIncPct !== undefined) {
    lines.push(`- **Grant Share of Operating Income:** ${fmtPct(report.metrics.latestGrantOpIncPct)}`);
  }
  if (report.metrics.latestCreditRealizationPct !== undefined) {
    lines.push(`- **IRC §6418 Tax Credit Cash Realization:** ${fmtPct(report.metrics.latestCreditRealizationPct)}`);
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 832 / IAS 20 government grants & IRA §45X/§48E transferable tax credits verifier)._`,
  );
  return lines.join("\n");
}
