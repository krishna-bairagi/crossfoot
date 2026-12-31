/**
 * Crossfoot v13.6.0 — Enterprise Platform Super-Engine #14:
 * Institutional Project Finance, Infrastructure Debt Sizing, DSCR / LLCR / PLCR,
 * Distribution Lock-Up Trap, DSRA & Tax Equity Flip Audit Engine.
 *
 * 100% Deterministic · Zero-Upload · XLSX + CSV + PDF Parity.
 * Built for Infrastructure / Renewable / Energy / Data-Center Project Finance Desks
 * (Macquarie, Brookfield, GIP, KKR Infra, JPMorgan / MUFG / SMBC Project Finance).
 *
 * Proves:
 *  1. Multi-Period CFADS Waterfall (Project Revenue − OpEx − Maintenance CapEx − Cash Taxes === CFADS)
 *  2. Total Debt Service Footing (Scheduled Principal + Cash Interest + Fees === Total Debt Service)
 *  3. Period DSCR (CFADS ÷ Total Debt Service), Min DSCR & Avg DSCR Proofs
 *  4. Distribution Lock-Up Covenant Trap (<1.15× Watch; FAIL if Equity Distributions paid while locked up!)
 *     & Event of Default Debt Service Coverage Breach (<1.05× FAIL)
 *  5. LLCR (NPV of Loan-Life CFADS ÷ Debt) & PLCR (NPV of Project-Life CFADS ÷ Debt) Proofs + Tail Check (PLCR >= LLCR)
 *  6. Sources & Uses Balance (Senior Project Debt + Tax Equity + Sponsor Equity === Total Project Cost)
 *     & Debt-to-Total-Capital Gearing Proof
 *  7. Debt Service Reserve Account (DSRA) Funding Adequacy Proof (Stated DSRA >= Required DSRA)
 *  8. Tax Equity Partnership Flip Proofs (Pre-Flip & Post-Flip Tax/Cash Allocation === 100%, Flip Target IRR)
 *  9. Fail-Closed Formula Error Gate (`EVAL_ERROR` / `#DIV/0!` / `#REF!` / `#VALUE!` / `#NUM!` / `#N/A`).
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

export type PfCheckKind =
  | "PF_CFADS_WATERFALL"
  | "PF_DSCR_COVENANT"
  | "PF_LLCR_PLCR_SIZING"
  | "PF_DSRA_TAX_EQUITY"
  | "PF_EVAL_ERROR";

export type PfCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface PfCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface PfAuditCheck {
  id: string;
  kind: PfCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE";
  currency: string;
  status: PfCheckStatus;
  severity: AuditSeverity;
  detail: string;
  refs: PfCellRef[];
}

export interface PfPeriodSummary {
  periodLabel: string;
  col: number;
  revenue?: number;
  opex?: number;
  maintCapex?: number;
  cashTaxes?: number;
  cfads?: number;
  principal?: number;
  interest?: number;
  debtService?: number;
  dscrX?: number;
  equityDistribution?: number;
  lockedUp: boolean;
  inDefault: boolean;
}

export interface ProjectFinanceMetrics {
  currency: string;
  totalProjectCost?: number;
  seniorProjectDebt?: number;
  taxEquityCommitment?: number;
  sponsorEquity?: number;
  gearingPct?: number;
  debtInterestRatePct?: number;
  minDscrX?: number;
  avgDscrX?: number;
  lockupThresholdX: number;
  defaultThresholdX: number;
  lockedUpPeriodCount: number;
  defaultPeriodCount: number;
  npvCfadsLoanLife?: number;
  npvCfadsProjectLife?: number;
  llcrX?: number;
  plcrX?: number;
  dsraBalance?: number;
  dsraRequired?: number;
  preFlipTaxEquityPct?: number;
  preFlipSponsorPct?: number;
  postFlipTaxEquityPct?: number;
  postFlipSponsorPct?: number;
  taxEquityTargetIrrPct?: number;
  periodCount: number;
  pfScore: number;
  pfGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface ProjectFinanceReport {
  engine: "Crossfoot Project Finance, Debt Sizing (DSCR / LLCR / PLCR), Lock-Up & Tax Equity Flip Audit Engine";
  version: string;
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: ProjectFinanceMetrics;
  periods: PfPeriodSummary[];
  checks: PfAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface ProjectFinanceInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface ProjectFinanceOptions {
  currency?: string;
  materiality?: number;
  lockupDscrX?: number;
  defaultDscrX?: number;
  discountRatePct?: number;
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

export function formatPfMoney(value: number, currency = "USD"): string {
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

function parsePfCell(
  cell: XlsxCellModel | undefined,
  kind: "MONEY" | "PCT" | "MULTIPLE",
  moneyScale: number,
  sheetLocale: "AUTO" | "US" | "EU",
  sheetPctDecimalMode: boolean,
  rowLabel = "",
  disableRowScale = false,
): number | undefined {
  if (!cell) return undefined;
  const rawVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (rawVal === undefined || rawVal === null || typeof rawVal === "boolean") return undefined;

  // RT126-04 & RT126-07: Never double-scale already-scaled PDF cells, and honor explicit single-unit row overrides like "($)" or "(USD)"!
  let effScale = moneyScale;
  if (kind === "MONEY" && rowLabel && !disableRowScale) {
    const rowScale = detectBannerMoneyScale(rowLabel);
    if (rowScale !== 1) {
      effScale = rowScale;
    } else if (
      /\(\s*(?:us\$|c\$|a\$|nz\$|hk\$|s\$|r\$|[$€£¥₹₩]|usd|eur|gbp|jpy|cad|aud|chf|inr)\s*\)/i.test(rowLabel) &&
      !/\b(?:k|m|mm|mn|bn|000s?|thousands?|millions?|billions?)\b/i.test(rowLabel)
    ) {
      effScale = 1;
    }
  }

  if (typeof rawVal === "number") {
    if (!Number.isFinite(rawVal)) return undefined;
    if (kind === "PCT") {
      const fmt = (cell.numFmt ?? "").toLowerCase();
      if (cell.isPercentFmt || fmt.includes("%")) return rawVal * 100;
      if (sheetPctDecimalMode && Math.abs(rawVal) <= 2.5 && rawVal !== 0) return rawVal * 100;
      return rawVal;
    }
    if (kind === "MULTIPLE") return rawVal;
    return rawVal * effScale;
  }

  if (typeof rawVal === "string") {
    if (isErrorCode(rawVal)) return undefined;
    const s = cleanText(rawVal);
    if (!s || /^[-–—]+$/.test(s)) return undefined;
    let inner = s;
    const hadPercent = /%\s*\)?$/.test(inner);
    if (hadPercent) {
      // RT126-16: Reject percent strings in non-PCT fields!
      if (kind !== "PCT") return undefined;
      inner = inner.replace(/%(?=\s*\)?$)/, "").trim();
    }
    const hadMultiple = /[x×]\s*\)?$/i.test(inner);
    if (hadMultiple) {
      // RT126-16: Reject multiple strings ("35x") in non-MULTIPLE fields!
      if (kind !== "MULTIPLE") return undefined;
      inner = inner.replace(/[x×](?=\s*\)?$)/i, "").trim();
    }

    const ccyPrefixRe = /^(?:US\$|C\$|A\$|NZ\$|HK\$|S\$|R\$|MX\$|NT\$|CHF|EUR|GBP|USD|JPY|CAD|AUD|SEK|NOK|DKK|INR|KRW|PLN|AED|SAR|CNY|RMB|ZAR|[$€£¥₹₩])\s*/i;
    let neg = false;
    let hadCcy = false;
    if (inner.startsWith("-") || inner.startsWith("−")) {
      neg = !neg;
      inner = inner.slice(1).trim();
    } else if (inner.startsWith("+")) {
      inner = inner.slice(1).trim();
    }
    if (ccyPrefixRe.test(inner)) {
      hadCcy = true;
      inner = inner.replace(ccyPrefixRe, "").trim();
    }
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
    if (ccyPrefixRe.test(inner)) {
      hadCcy = true;
      inner = inner.replace(ccyPrefixRe, "").trim();
    }
    if (hadCcy && kind !== "MONEY") return undefined;

    let suffixMult = 1;
    let hadExplicitSuffix = false;
    const sufMatch = inner.match(/(BN|MM|MN|[BMK])$/i);
    if (sufMatch && kind === "MONEY") {
      const suf = sufMatch[1]!.toUpperCase();
      inner = inner.slice(0, inner.length - suf.length).trim();
      hadExplicitSuffix = true;
      if (suf === "B" || suf === "BN") suffixMult = 1e9;
      else if (suf === "M" || suf === "MM" || suf === "MN") suffixMult = 1e6;
      else if (suf === "K") suffixMult = 1e3;
    }

    // RT126-09: Allow year-like numeric values ("2025") in already-classified data rows!
    const pfn = parseFinancialNumber(inner, { locale: sheetLocale, bannerScale: 1n, allowYearLikeNumber: true });
    if (!pfn) return undefined;
    const parsed = Number(pfn.valueMicro) / 1_000_000;
    if (!Number.isFinite(parsed)) return undefined;
    const signed = neg ? -Math.abs(parsed) : parsed;

    if (kind === "PCT") {
      if (hadPercent) return signed;
      if (sheetPctDecimalMode && Math.abs(signed) <= 2.5 && signed !== 0) return signed * 100;
      return signed;
    }
    if (kind === "MULTIPLE") return signed;
    return signed * (hadExplicitSuffix ? suffixMult : effScale);
  }

  return undefined;
}

interface PfScalarPoint {
  val: number;
  ref: PfCellRef;
  rawNum?: number;
  isExplicitPct?: boolean;
}

interface PeriodSeriesPoint {
  col: number;
  periodLabel: string;
  val: number;
  ref: PfCellRef;
}

interface ParsedPfSheet {
  sheetName: string;
  currency: string;
  moneyScale: number;
  score: number;
  explicitPfSignals: number;
  hasCorePfAnchor: boolean;
  errorRefs: Array<{ ref: PfCellRef; code: string }>;
  periodCols: Array<{ col: number; label: string }>;
  // Multi-period CFADS & Debt Service series
  revenueSeries: Map<number, PeriodSeriesPoint>;
  opexSeries: Map<number, PeriodSeriesPoint>;
  maintCapexSeries: Map<number, PeriodSeriesPoint>;
  cashTaxesSeries: Map<number, PeriodSeriesPoint>;
  cfadsSeries: Map<number, PeriodSeriesPoint>;
  principalSeries: Map<number, PeriodSeriesPoint>;
  interestSeries: Map<number, PeriodSeriesPoint>;
  debtFeesSeries: Map<number, PeriodSeriesPoint>;
  debtServiceSeries: Map<number, PeriodSeriesPoint>;
  dscrSeries: Map<number, PeriodSeriesPoint>;
  equityDistSeries: Map<number, PeriodSeriesPoint>;
  // Summary / Debt Sizing / DSRA / Tax Equity scalars
  totalProjectCost?: PfScalarPoint;
  seniorProjectDebt?: PfScalarPoint;
  taxEquityCommitment?: PfScalarPoint;
  sponsorEquity?: PfScalarPoint;
  gearingReported?: PfScalarPoint;
  debtInterestRatePct?: PfScalarPoint;
  minDscrReported?: PfScalarPoint;
  avgDscrReported?: PfScalarPoint;
  npvCfadsLoanLife?: PfScalarPoint;
  npvCfadsProjectLife?: PfScalarPoint;
  llcrReported?: PfScalarPoint;
  plcrReported?: PfScalarPoint;
  dsraBalance?: PfScalarPoint;
  dsraRequired?: PfScalarPoint;
  preFlipTaxEquityPct?: PfScalarPoint;
  preFlipSponsorPct?: PfScalarPoint;
  postFlipTaxEquityPct?: PfScalarPoint;
  postFlipSponsorPct?: PfScalarPoint;
  taxEquityTargetIrrPct?: PfScalarPoint;
}

function extractSheetPf(
  sheet: XlsxSheetModel,
  forcedCurrency?: string,
  opts?: { disableBannerScale?: boolean; sourceKind?: "xlsx" | "pdf" },
): ParsedPfSheet {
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
      if (/\d\.\d{3},\d{1,3}\b|\b\d+,\d{1,3}\s*[%x×]/i.test(rv)) euEvidence++;
      else if (/\d,\d{3}\.\d{1,3}\b|\b\d+\.\d{1,3}\s*[%x×]/i.test(rv)) usEvidence++;
    }
  }
  const sheetLocale: "AUTO" | "US" | "EU" = euEvidence > 0 && euEvidence >= usEvidence ? "EU" : usEvidence > 0 ? "US" : "AUTO";

  // Infer sheet-wide percentage storage mode (decimal vs whole-pct) — RT126-11: scan label cols 1..2!
  let pctDecVotes = 0;
  let pctWholeVotes = 0;
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    let lblCol = 1;
    let lbl = "";
    for (let c = 1; c <= Math.min(maxCol, 2); c++) {
      const cand = rm.get(c);
      const cv = cand?.evaluatedValue ?? cand?.cachedValue;
      if (typeof cv === "string" && cleanText(cv).length > 0 && !/^[\d$€£¥₹₩().,%\-+]+$/.test(cleanText(cv))) {
        lblCol = c;
        lbl = cleanText(cv).toLowerCase();
        break;
      }
    }
    if (!/(?:%|\bpct\b|\bgearing\b|\birr\b|\binterest\s*rate\b|\bdiscount\s*rate\b|\bflip\b|\ballocation\b)/.test(lbl)) continue;
    for (const [col, cell] of rm.entries()) {
      if (col <= lblCol) continue;
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof rv === "number" && Number.isFinite(rv) && rv !== 0) {
        if (cell.isPercentFmt || (cell.numFmt ?? "").includes("%")) pctDecVotes += 3;
        else if (Math.abs(rv) > 2.5 && Math.abs(rv) <= 100) pctWholeVotes += 2;
        else if (Math.abs(rv) > 0 && Math.abs(rv) <= 1.0) pctDecVotes += 1;
      }
    }
  }
  const sheetPctDecimalMode = pctWholeVotes > 0 && pctDecVotes === 0 ? false : pctDecVotes >= pctWholeVotes;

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
  const disableRowScale = Boolean(opts?.disableBannerScale);
  const moneyScale = disableRowScale ? 1 : detectBannerMoneyScale(bannerText);

  // Detect period columns (Year 1..N, Y1..YN, FY2026..FY2035, 2026..2035, Q1..Q4, H1 2026/SA1, Jun-26, Period 1..N) — RT126-15!
  const periodHdrRe =
    /^(?:(?:yr|year|y|period|p|sa)\s*\d{1,2}|fy\s*(?:20)?\d{2}[aepf]?|20\d{2}[aepf]?|q[1-4](?:\s*'?\d{2,4})?|(?:[12]h|h[12]|sa)\s*'?\d{1,4}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[-\s']?\d{2,4})$/i;
  let periodHeaderRow: number | undefined;
  const periodCols: Array<{ col: number; label: string }> = [];
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    const found: Array<{ col: number; label: string }> = [];
    for (const [col, cell] of [...rm.entries()].sort((a, b) => a[0] - b[0])) {
      if (col === 1) continue;
      const v = cell.evaluatedValue ?? cell.cachedValue;
      if (typeof v !== "string" && typeof v !== "number") continue;
      const txt = cleanText(String(v));
      if (!txt || /\b(?:total|sum|avg|average|min|max|notes?|comments?)\b/i.test(txt)) continue;
      if (periodHdrRe.test(txt)) {
        found.push({ col, label: txt });
      }
    }
    if (found.length >= 2) {
      periodHeaderRow = r;
      periodCols.push(...found);
      break;
    }
  }
  if (periodCols.length === 0) {
    // Fallback for single-period tables (e.g. Year 1 / Base Case)
    for (let r = 1; r <= Math.min(maxRow, 6); r++) {
      const rm = byRow.get(r);
      if (!rm) continue;
      for (const [col, cell] of [...rm.entries()].sort((a, b) => a[0] - b[0])) {
        if (col === 1) continue;
        const v = cell.evaluatedValue ?? cell.cachedValue;
        if (typeof v === "string") {
          const txt = cleanText(v);
          if (/^(?:(?:yr|year|y)\s*\d{1,2}|fy\s*(?:20)?\d{2}[aepf]?|20\d{2}[aepf]?|base(?:\s*case)?|p50|p90|summary|model)$/i.test(txt)) {
            periodHeaderRow = r;
            periodCols.push({ col, label: txt });
          }
        }
      }
      if (periodCols.length > 0) break;
    }
  }

  const out: ParsedPfSheet = {
    sheetName: sheet.name,
    currency,
    moneyScale,
    score: 0,
    explicitPfSignals: 0,
    hasCorePfAnchor: false,
    errorRefs: [],
    periodCols,
    revenueSeries: new Map(),
    opexSeries: new Map(),
    maintCapexSeries: new Map(),
    cashTaxesSeries: new Map(),
    cfadsSeries: new Map(),
    principalSeries: new Map(),
    interestSeries: new Map(),
    debtFeesSeries: new Map(),
    debtServiceSeries: new Map(),
    dscrSeries: new Map(),
    equityDistSeries: new Map(),
  };

  // Fail-closed error scan
  for (let r = 1; r <= maxRow; r++) {
    const rm = byRow.get(r);
    if (!rm) continue;
    const c1 = rm.get(1)?.evaluatedValue ?? rm.get(1)?.cachedValue;
    const rowLbl = typeof c1 === "string" ? cleanText(c1) : "";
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
  let explicitPfSignals = 0;
  if (/\b(?:project\s*finance|cfads|dscr|llcr|plcr|dsra|debt\s*sizing|debt\s*sculpting|tax\s*equity|partnership\s*flip|infrastructure\s*debt)\b/i.test(bannerText)) {
    domainSignals += 3;
    explicitPfSignals += 2;
    out.hasCorePfAnchor = true;
  }

  const readSeries = (
    r: number,
    rm: Map<number, XlsxCellModel>,
    label: string,
    kind: "MONEY" | "PCT" | "MULTIPLE",
    target: Map<number, PeriodSeriesPoint>,
  ) => {
    const colsToScan = periodCols.length > 0 ? periodCols : [{ col: 2, label: "Period 1" }];
    for (const pc of colsToScan) {
      if (target.has(pc.col)) continue;
      const val = parsePfCell(rm.get(pc.col), kind, moneyScale, sheetLocale, sheetPctDecimalMode, label, disableRowScale);
      if (val !== undefined) {
        target.set(pc.col, {
          col: pc.col,
          periodLabel: pc.label,
          val,
          ref: { sheet: sheet.name, address: `${colToLetters(pc.col)}${r}`, label, sourceKind },
        });
      }
    }
  };

  // RT126-22: Scan all columns up to maxCol (not capped at col F) & record rawNum/isExplicitPct for pair reconciliation (RT126-11)!
  const readScalar = (
    r: number,
    rm: Map<number, XlsxCellModel>,
    label: string,
    kind: "MONEY" | "PCT" | "MULTIPLE",
    startCol = 2,
  ): PfScalarPoint | undefined => {
    for (let c = startCol; c <= maxCol; c++) {
      const cell = rm.get(c);
      const val = parsePfCell(cell, kind, moneyScale, sheetLocale, sheetPctDecimalMode, label, disableRowScale);
      if (val !== undefined) {
        const rv = cell?.evaluatedValue ?? cell?.cachedValue;
        const isExplicitPct = Boolean(
          cell?.isPercentFmt ||
            (cell?.numFmt ?? "").includes("%") ||
            (typeof rv === "string" && /%\s*\)?$/.test(cleanText(rv))),
        );
        return {
          val,
          ref: { sheet: sheet.name, address: `${colToLetters(c)}${r}`, label, sourceKind },
          rawNum: typeof rv === "number" ? rv : undefined,
          isExplicitPct,
        };
      }
    }
    return undefined;
  };

  for (let r = 1; r <= maxRow; r++) {
    if (periodHeaderRow !== undefined && r === periodHeaderRow) continue;
    const rm = byRow.get(r);
    if (!rm) continue;
    let label = "";
    let labelCol = 1;
    for (let c = 1; c <= Math.min(maxCol, 2); c++) {
      const v = rm.get(c)?.evaluatedValue ?? rm.get(c)?.cachedValue;
      if (typeof v === "string" && !isErrorCode(v) && cleanText(v).length > 0 && !/^[\d$€£¥₹₩().,%\-+]+$/.test(cleanText(v))) {
        label = cleanText(v);
        labelCol = c;
        break;
      }
    }
    if (!label) continue;
    const low = label.toLowerCase();
    const scStart = labelCol + 1;

    // 1. Multi-period CFADS & Debt Service rows
    if (/\b(?:project\s*revenues?|ppa\s*revenues?|operating\s*revenues?|toll\s*revenues?|gross\s*revenues?|total\s*revenues?)\b/i.test(low) && !/\b(?:margin|growth|%|pct)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.revenueSeries);
    } else if (/\b(?:operating\s*expenses?|o&m\s*(?:expenses?|costs?)|project\s*opex|\bopex\b)\b/i.test(low) && !/\b(?:%|pct|margin|ratio)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.opexSeries);
    } else if (/\b(?:maintenance\s*capex|major\s*maintenance(?:\s*reserve)?|sustaining\s*capex|mmra\s*funding)\b/i.test(low) && !/\b(?:%|pct|balance|ending|opening|beginning|account)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.maintCapexSeries);
    } else if (/\b(?:cash\s*(?:income\s*)?taxes?|project\s*taxes?)\b/i.test(low) && !/\b(?:rate|%|pct|equity|credit)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.cashTaxesSeries);
    } else if (/\b(?:npv\s*(?:of\s*)?cfads\s*\(?loan\s*life\)?|pv\s*(?:of\s*)?cfads\s*\(?loan\s*life\)?|loan[\s-]*life\s*cfads\s*npv)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.npvCfadsLoanLife) {
        out.npvCfadsLoanLife = v;
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (/\b(?:npv\s*(?:of\s*)?cfads\s*\(?project\s*life\)?|pv\s*(?:of\s*)?cfads\s*\(?project\s*life\)?|project[\s-]*life\s*cfads\s*npv)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.npvCfadsProjectLife) {
        out.npvCfadsProjectLife = v;
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (/\b(?:\bcfads\b|cash\s*flow\s*available\s*for\s*debt\s*service)\b/i.test(low) && !/\b(?:npv|pv|ratio|margin|%|pct)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.cfadsSeries);
      if (out.cfadsSeries.size > 0) {
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (/\b(?:scheduled\s*principal(?:\s*repayment)?|debt\s*principal(?:\s*repayment)?|senior\s*principal)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.principalSeries);
    } else if (/\b(?:cash\s*interest(?:\s*expense)?|senior\s*debt\s*interest|project\s*debt\s*interest|interest\s*expense)\b/i.test(low) && !/\b(?:rate|%|pct|coverage)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.interestSeries);
    } else if (/\b(?:commitment\s*(?:&|and)?\s*agency\s*fees?|debt\s*service\s*fees?|agency\s*fees?)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.debtFeesSeries);
    } else if (/\b(?:total\s*debt\s*service|senior\s*debt\s*service|scheduled\s*debt\s*service)\b/i.test(low) && !/\b(?:reserve|dsra|coverage|dscr|ratio)\b/i.test(low)) {
      readSeries(r, rm, label, "MONEY", out.debtServiceSeries);
      if (out.debtServiceSeries.size > 0) {
        domainSignals += 2;
        explicitPfSignals += 1;
      }
    } else if (/\b(?:minimum\s*dscr|min\.?\s*dscr)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.minDscrReported) {
        out.minDscrReported = v;
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (/\b(?:average\s*dscr|avg\.?\s*dscr)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.avgDscrReported) {
        out.avgDscrReported = v;
        domainSignals += 2;
        explicitPfSignals += 1;
        out.hasCorePfAnchor = true;
      }
    } else if (
      /\b(?:period\s*dscr|annual\s*dscr|\bdscr\b|debt\s*service\s*coverage(?:\s*ratio)?)\b/i.test(low) &&
      !/\b(?:min|minimum|avg|average|lock[\s-]*up|default|covenant|threshold|target|sculpted|max|maximum|sizing|p50|p90|p99)\b/i.test(low)
    ) {
      readSeries(r, rm, label, "MULTIPLE", out.dscrSeries);
      if (out.dscrSeries.size > 0) {
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (
      /\b(?:equity\s*distributions?|sponsor\s*distributions?|distributions?\s*to\s*equity)\b/i.test(low) &&
      !/\b(?:cash\s*available\s*for|cafe|pre[\s-]*sweep|contribution|injection)\b/i.test(low)
    ) {
      readSeries(r, rm, label, "MONEY", out.equityDistSeries);
      if (out.equityDistSeries.size > 0) domainSignals += 1;
    }
    // 2. Debt Sizing, LLCR / PLCR, DSRA & Sources/Uses scalars
    else if (/\b(?:total\s*project\s*cost|total\s*uses(?:\s*of\s*funds)?|total\s*capital\s*cost)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.totalProjectCost) {
        out.totalProjectCost = v;
        domainSignals += 2;
        explicitPfSignals += 1;
      }
    } else if (/\b(?:senior\s*project\s*debt|project\s*debt(?:\s*facility)?|sized\s*senior\s*debt|term\s*loan\s*facility)\b/i.test(low) && !/\b(?:interest|service|ratio|%|pct)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.seniorProjectDebt) {
        out.seniorProjectDebt = v;
        domainSignals += 2;
        explicitPfSignals += 1;
      }
    } else if (/\b(?:tax\s*equity(?:\s*(?:commitment|investment|contribution|financing))?)\b/i.test(low) && !/\b(?:%|pct|irr|flip|pre|post|allocation)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.taxEquityCommitment) {
        out.taxEquityCommitment = v;
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (
      /\b(?:sponsor\s*equity(?:\s*(?:contribution|commitment))?|developer\s*equity|common\s*equity|preferred\s*equity|member\s*equity|shareholder\s*equity|project\s*equity|equity\s*contribution)\b/i.test(low) &&
      !/\b(?:%|pct|irr|flip|pre|post|allocation|distribution)\b/i.test(low)
    ) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.sponsorEquity) {
        out.sponsorEquity = v;
        domainSignals += 2;
      }
    } else if (/\b(?:debt[\s-]*to[\s-]*capital|debt\s*gearing|project\s*gearing|leverage\s*ratio\s*\(%\))\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.gearingReported) out.gearingReported = v;
    } else if (/\b(?:senior\s*debt\s*interest\s*rate|project\s*debt\s*rate|all[\s-]*in\s*debt\s*rate|debt\s*discount\s*rate)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.debtInterestRatePct) out.debtInterestRatePct = v;
    } else if (/\b(?:\bllcr\b|loan\s*life\s*coverage(?:\s*ratio)?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.llcrReported) {
        out.llcrReported = v;
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (/\b(?:\bplcr\b|project\s*life\s*coverage(?:\s*ratio)?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "MULTIPLE", scStart);
      if (v && !out.plcrReported) {
        out.plcrReported = v;
        domainSignals += 3;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (
      /\b(?:required\s*dsra|dsra\s*(?:required|requirement|target|minimum)|target\s*dsra|minimum\s*dsra|debt\s*service\s*reserve(?:\s*account)?\s*(?:required|requirement|target|minimum)|required\s*debt\s*service\s*reserve(?:\s*account)?)\b/i.test(low)
    ) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.dsraRequired) {
        out.dsraRequired = v;
        domainSignals += 2;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (
      /\b(?:dsra\s*balance|funded\s*dsra|debt\s*service\s*reserve(?:\s*account)?)\b/i.test(low) &&
      !/\b(?:required|requirement|target|minimum|shortfall|ratio|months?)\b/i.test(low)
    ) {
      const v = readScalar(r, rm, label, "MONEY", scStart);
      if (v && !out.dsraBalance) {
        out.dsraBalance = v;
        domainSignals += 2;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    }
    // 3. Tax Equity Partnership Flip Allocations & Target IRR
    else if (/\b(?:pre[\s-]*flip\s*tax\s*equity(?:\s*(?:allocation|share))?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.preFlipTaxEquityPct) {
        out.preFlipTaxEquityPct = v;
        domainSignals += 2;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (/\b(?:pre[\s-]*flip\s*sponsor(?:\s*(?:allocation|share))?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.preFlipSponsorPct) out.preFlipSponsorPct = v;
    } else if (/\b(?:post[\s-]*flip\s*tax\s*equity(?:\s*(?:allocation|share))?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.postFlipTaxEquityPct) {
        out.postFlipTaxEquityPct = v;
        domainSignals += 2;
        explicitPfSignals += 2;
        out.hasCorePfAnchor = true;
      }
    } else if (/\b(?:post[\s-]*flip\s*sponsor(?:\s*(?:allocation|share))?)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.postFlipSponsorPct) out.postFlipSponsorPct = v;
    } else if (/\b(?:tax\s*equity\s*(?:flip\s*)?target\s*irr|flip\s*yield|target\s*flip\s*irr)\b/i.test(low)) {
      const v = readScalar(r, rm, label, "PCT", scStart);
      if (v && !out.taxEquityTargetIrrPct) {
        out.taxEquityTargetIrrPct = v;
        domainSignals += 2;
        explicitPfSignals += 1;
        out.hasCorePfAnchor = true;
      }
    }
  }

  // RT126-11: Reconcile mixed-format Flip pairs (e.g., unformatted 99 + unformatted 1 on a sheet with a formatted 8.5% IRR)!
  const reconcilePctPair = (a?: PfScalarPoint, b?: PfScalarPoint) => {
    if (!a || !b) return;
    if (!a.isExplicitPct && !b.isExplicitPct && a.rawNum !== undefined && b.rawNum !== undefined) {
      const rawSum = a.rawNum + b.rawNum;
      const curSum = a.val + b.val;
      if (Math.abs(rawSum - 100) < Math.abs(curSum - 100) && Math.abs(rawSum - 100) <= 1.0) {
        a.val = a.rawNum;
        b.val = b.rawNum;
      } else if (Math.abs(rawSum - 1) <= 0.01 && Math.abs(rawSum * 100 - 100) < Math.abs(curSum - 100)) {
        a.val = a.rawNum * 100;
        b.val = b.rawNum * 100;
      }
    }
  };
  reconcilePctPair(out.preFlipTaxEquityPct, out.preFlipSponsorPct);
  reconcilePctPair(out.postFlipTaxEquityPct, out.postFlipSponsorPct);

  out.score = domainSignals;
  out.explicitPfSignals = explicitPfSignals;
  return out;
}

function extractPdfPf(pdfDoc: PdfExtractionResult, forcedCurrency?: string): ParsedPfSheet | undefined {
  let best: ParsedPfSheet | undefined;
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
    const maxCellCol = tbl.rows.reduce(
      (mx, row) => Math.max(mx, ...row.cells.map((c) => c.colIndex)),
      -1,
    );
    const numDataCols = Number.isFinite(minCellCol) && maxCellCol >= minCellCol ? maxCellCol - minCellCol + 1 : 0;
    const firstHdr = (tbl.headers[0] ?? "").trim();
    const firstHdrIsPeriod =
      /^(?:(?:yr|year|y|period|p|sa)\s*\d{1,2}|fy\s*(?:20)?\d{2}[aepf]?|20\d{2}[aepf]?|q[1-4](?:\s*'?\d{2,4})?|(?:[12]h|h[12]|sa)\s*'?\d{1,4}|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[-\s']?\d{2,4})$/i.test(
        firstHdr,
      );
    // RT126-05: Broad label-header detection + consistent minCellCol shift across both branches!
    const firstHdrIsLabel =
      tbl.headers.length > 0 &&
      !firstHdrIsPeriod &&
      (/^(?:line\s*item|metric|item|description|label|account|category|particulars|caption|summary|project|parameter)$/i.test(firstHdr) ||
        /^[\($€£¥₹]/.test(firstHdr) ||
        (numDataCols > 0 && tbl.headers.length === numDataCols + 1));
    const toCellVal = (c: { parsed?: { valueMicro: bigint; isPercent?: boolean } | null; rawText?: string }): string | number => {
      if (c.parsed) {
        const valNum = Number(c.parsed.valueMicro) / 1_000_000;
        return c.parsed.isPercent ? `${valNum}%` : valNum;
      }
      return c.rawText ?? "";
    };
    const shift = minCellCol === 0 ? 2 : 1;
    if (firstHdrIsLabel) {
      tbl.headers.forEach((h, idx) => addCell(2, idx + 1, h));
      tbl.rows.forEach((row, rIdx) => {
        const rNum = rIdx + 3;
        addCell(rNum, 1, row.label);
        row.cells.forEach((c) => {
          addCell(rNum, c.colIndex + shift, toCellVal(c));
        });
      });
    } else {
      addCell(2, 1, "Line Item");
      tbl.headers.forEach((h, idx) => addCell(2, idx + 2, h));
      tbl.rows.forEach((row, rIdx) => {
        const rNum = rIdx + 3;
        addCell(rNum, 1, row.label);
        row.cells.forEach((c) => {
          addCell(rNum, c.colIndex + shift, toCellVal(c));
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
    const parsed = extractSheetPf(synthSheet, currency, { disableBannerScale: true, sourceKind: "pdf" });
    if (!best || parsed.score > best.score) best = parsed;
  }
  return best;
}

function inferPeriodsPerYear(labels: string[]): number {
  if (labels.length === 0) return 1;
  let qCnt = 0;
  let hCnt = 0;
  let mCnt = 0;
  for (const raw of labels) {
    const l = raw.trim();
    if (/^q[1-4](?:\s*'?\d{2,4})?$/i.test(l)) qCnt++;
    else if (/^(?:[12]h|h[12]|sa)\s*'?\d{1,4}$/i.test(l)) hCnt++;
    else if (/^(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[-\s']?\d{2,4}$/i.test(l)) mCnt++;
  }
  if (qCnt >= Math.ceil(labels.length / 2)) return 4;
  if (hCnt >= Math.ceil(labels.length / 2)) return 2;
  if (mCnt >= Math.ceil(labels.length / 2)) return 12;
  return 1;
}

function parseElapsedPeriodNumber(label: string): number | undefined {
  const s = label.trim();
  const yr = s.match(/^(?:yr|year|y|period|p|sa)\s*(\d{1,2})$/i);
  if (yr) return Number(yr[1]);
  const fy = s.match(/^(?:fy\s*)?(20\d{2})[aepf]?$/i);
  if (fy) return Number(fy[1]);
  const qy = s.match(/^q([1-4])\s*'?(\d{2,4})?$/i);
  if (qy) {
    const q = Number(qy[1]);
    const y = qy[2] ? (qy[2].length === 2 ? 2000 + Number(qy[2]) : Number(qy[2])) : 0;
    return y * 4 + q;
  }
  const hy = s.match(/^(?:([12])h|h([12]))\s*'?(\d{2,4})?$/i);
  if (hy) {
    const h = Number(hy[1] ?? hy[2]);
    const y = hy[3] ? (hy[3].length === 2 ? 2000 + Number(hy[3]) : Number(hy[3])) : 0;
    return y * 2 + h;
  }
  return undefined;
}

export function runProjectFinanceAudit(
  input: ProjectFinanceInput,
  options?: ProjectFinanceOptions,
): ProjectFinanceReport {
  const evaluatedAtIso = new Date().toISOString();
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook";
  const rawLockupX = options?.lockupDscrX ?? 1.15;
  const defaultThresholdX = options?.defaultDscrX ?? 1.05;
  const warnings: string[] = [];
  let lockupThresholdX = rawLockupX;
  if (rawLockupX < defaultThresholdX) {
    warnings.push(
      `Inverted DSCR thresholds provided (lockupDscrX=${rawLockupX.toFixed(2)}× < defaultDscrX=${defaultThresholdX.toFixed(2)}×); clamping Lock-Up threshold to ${defaultThresholdX.toFixed(2)}×.`,
    );
    lockupThresholdX = defaultThresholdX;
  }

  let best: ParsedPfSheet | undefined;
  if (input.xlsxModel) {
    const cands = input.xlsxModel.sheets.map((s) => extractSheetPf(s, options?.currency));
    const sorted = [...cands].sort((a, b) => b.score - a.score);
    if (sorted.length > 0 && sorted[0]!.score > 0) {
      const primary = sorted[0]!;
      best = primary;
      // RT126-08: Merge complementary Project Finance tabs (e.g., CashFlows + Sources_Uses / DSRA) without dropping either tab!
      for (let i = 1; i < sorted.length; i++) {
        const sec = sorted[i]!;
        if (sec.score < 2 && !sec.hasCorePfAnchor) continue;
        // Adopt series schedule if primary lacks multi-period CFADS/DSCR while secondary has it
        const primaryHasSeries = primary.cfadsSeries.size > 0 || primary.debtServiceSeries.size > 0 || primary.dscrSeries.size > 0;
        const secHasSeries = sec.cfadsSeries.size > 0 || sec.debtServiceSeries.size > 0 || sec.dscrSeries.size > 0;
        if (!primaryHasSeries && secHasSeries) {
          primary.periodCols = sec.periodCols;
          primary.revenueSeries = sec.revenueSeries;
          primary.opexSeries = sec.opexSeries;
          primary.maintCapexSeries = sec.maintCapexSeries;
          primary.cashTaxesSeries = sec.cashTaxesSeries;
          primary.cfadsSeries = sec.cfadsSeries;
          primary.principalSeries = sec.principalSeries;
          primary.interestSeries = sec.interestSeries;
          primary.debtFeesSeries = sec.debtFeesSeries;
          primary.debtServiceSeries = sec.debtServiceSeries;
          primary.dscrSeries = sec.dscrSeries;
          primary.equityDistSeries = sec.equityDistSeries;
        }
        // Merge missing scalars from complementary PF tabs
        if (!primary.totalProjectCost && sec.totalProjectCost) primary.totalProjectCost = sec.totalProjectCost;
        if (!primary.seniorProjectDebt && sec.seniorProjectDebt) primary.seniorProjectDebt = sec.seniorProjectDebt;
        if (!primary.taxEquityCommitment && sec.taxEquityCommitment) primary.taxEquityCommitment = sec.taxEquityCommitment;
        if (!primary.sponsorEquity && sec.sponsorEquity) primary.sponsorEquity = sec.sponsorEquity;
        if (!primary.gearingReported && sec.gearingReported) primary.gearingReported = sec.gearingReported;
        if (!primary.debtInterestRatePct && sec.debtInterestRatePct) primary.debtInterestRatePct = sec.debtInterestRatePct;
        if (!primary.minDscrReported && sec.minDscrReported) primary.minDscrReported = sec.minDscrReported;
        if (!primary.avgDscrReported && sec.avgDscrReported) primary.avgDscrReported = sec.avgDscrReported;
        if (!primary.npvCfadsLoanLife && sec.npvCfadsLoanLife) primary.npvCfadsLoanLife = sec.npvCfadsLoanLife;
        if (!primary.npvCfadsProjectLife && sec.npvCfadsProjectLife) primary.npvCfadsProjectLife = sec.npvCfadsProjectLife;
        if (!primary.llcrReported && sec.llcrReported) primary.llcrReported = sec.llcrReported;
        if (!primary.plcrReported && sec.plcrReported) primary.plcrReported = sec.plcrReported;
        if (!primary.dsraBalance && sec.dsraBalance) primary.dsraBalance = sec.dsraBalance;
        if (!primary.dsraRequired && sec.dsraRequired) primary.dsraRequired = sec.dsraRequired;
        if (!primary.preFlipTaxEquityPct && sec.preFlipTaxEquityPct) primary.preFlipTaxEquityPct = sec.preFlipTaxEquityPct;
        if (!primary.preFlipSponsorPct && sec.preFlipSponsorPct) primary.preFlipSponsorPct = sec.preFlipSponsorPct;
        if (!primary.postFlipTaxEquityPct && sec.postFlipTaxEquityPct) primary.postFlipTaxEquityPct = sec.postFlipTaxEquityPct;
        if (!primary.postFlipSponsorPct && sec.postFlipSponsorPct) primary.postFlipSponsorPct = sec.postFlipSponsorPct;
        if (!primary.taxEquityTargetIrrPct && sec.taxEquityTargetIrrPct) primary.taxEquityTargetIrrPct = sec.taxEquityTargetIrrPct;
        if (sec.errorRefs.length > 0) primary.errorRefs.push(...sec.errorRefs);
        if (sec.hasCorePfAnchor) primary.hasCorePfAnchor = true;
        primary.explicitPfSignals += sec.explicitPfSignals;
        primary.score += sec.score;
      }
    }
  }
  if ((!best || !best.hasCorePfAnchor || best.explicitPfSignals < 2 || best.score < 3) && input.pdfDoc) {
    const pdfCand = extractPdfPf(input.pdfDoc, options?.currency);
    if (pdfCand && pdfCand.hasCorePfAnchor && pdfCand.explicitPfSignals >= 2 && pdfCand.score >= 3) {
      best = pdfCand;
    }
  }

  const baseMetrics: ProjectFinanceMetrics = {
    currency: (options?.currency || best?.currency || "USD").toUpperCase(),
    lockupThresholdX,
    defaultThresholdX,
    lockedUpPeriodCount: 0,
    defaultPeriodCount: 0,
    periodCount: 0,
    pfScore: 0,
    pfGrade: "N/A",
  };

  if (!best || !best.hasCorePfAnchor || best.explicitPfSignals < 2 || best.score < 3) {
    return {
      engine: "Crossfoot Project Finance, Debt Sizing (DSCR / LLCR / PLCR), Lock-Up & Tax Equity Flip Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      periods: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Institutional Project Finance, CFADS / DSCR / LLCR / PLCR, DSRA, or Tax Equity Flip schedule detected."],
    };
  }

  const ccy = baseMetrics.currency;
  const checks: PfAuditCheck[] = [];
  let seq = 1;
  const nextId = () => `PF-${seq++}`;

  const localMoneyTol = (refVal: number) =>
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(Math.min(Math.abs(refVal) * 0.0025, 2_000_000), 1);
  // RT126-03: Covenant leakage (prohibited Lock-Up distribution) & DSRA shortfall use tight rounding tolerance unless caller explicitly sets materiality!
  const covenantMoneyTol = (refVal: number) =>
    options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(options.materiality, 1e-6)
      : Math.max(1, Math.abs(refVal) * 1e-6);
  const pctTol = 0.25;
  const multTol = 0.03;

  // 0. Fail-Closed Formula Error Scan
  if (best.errorRefs.length > 0) {
    const uniq = best.errorRefs.slice(0, 12);
    checks.push({
      id: nextId(),
      kind: "PF_EVAL_ERROR",
      sheetName: best.sheetName,
      category: "Formula Integrity",
      title: `Spreadsheet Formula Errors Detected on Project Finance Schedule (${best.errorRefs.length})`,
      unit: "MONEY",
      currency: ccy,
      status: "FAIL",
      severity: "RED",
      detail: `Fail-closed gate: ${uniq.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.code})`).join(", ")}.`,
      refs: uniq.map((e) => e.ref),
    });
  }

  // 1. Multi-Period CFADS Waterfall, Debt Service & DSCR Covenant Audit
  const allCols = new Set<number>([
    ...best.cfadsSeries.keys(),
    ...best.debtServiceSeries.keys(),
    ...best.dscrSeries.keys(),
    ...best.revenueSeries.keys(),
  ]);
  const orderedCols = [...allCols].sort((a, b) => a - b);
  const colLabelByCol = new Map(best.periodCols.map((p) => [p.col, p.label]));

  const periods: PfPeriodSummary[] = [];
  const computedDscrs: number[] = [];
  const cfadsStreamEntries: Array<{ elapsedIdx: number; cfads: number; debtService: number }> = [];
  let lockedUpCount = 0;
  let defaultCount = 0;
  let maxPeriodDebtService = 0;
  const orderedLabels = orderedCols.map((c) => colLabelByCol.get(c) ?? `Col ${colToLetters(c)}`);
  const periodsPerYear = inferPeriodsPerYear(orderedLabels);
  const firstParsedPeriodNum = orderedLabels.length > 0 ? parseElapsedPeriodNumber(orderedLabels[0]!) : undefined;

  for (let pIdx = 0; pIdx < orderedCols.length; pIdx++) {
    const col = orderedCols[pIdx]!;
    const pLabel = orderedLabels[pIdx]!;
    const rev = best.revenueSeries.get(col);
    const opex = best.opexSeries.get(col);
    const mCapex = best.maintCapexSeries.get(col);
    const taxes = best.cashTaxesSeries.get(col);
    const cfadsRep = best.cfadsSeries.get(col);

    // RT126-13: Respect expense sign convention! If OpEx/MaintCapEx are positive expenses, negative Cash Taxes is a PTC/ITC tax credit refund (increases CFADS).
    const expensesEnteredNegative =
      (opex !== undefined && opex.val < 0) ||
      (mCapex !== undefined && mCapex.val < 0 && (opex === undefined || opex.val <= 0));
    const effTaxOutflow =
      taxes === undefined ? 0 : expensesEnteredNegative ? Math.abs(taxes.val) : taxes.val;
    const computedCfads =
      rev !== undefined && (opex !== undefined || mCapex !== undefined || taxes !== undefined)
        ? rev.val - Math.abs(opex?.val ?? 0) - Math.abs(mCapex?.val ?? 0) - effTaxOutflow
        : undefined;
    const canonicalCfads = computedCfads ?? cfadsRep?.val;

    if (computedCfads !== undefined && cfadsRep !== undefined) {
      const diff = cfadsRep.val - computedCfads;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(Math.abs(computedCfads), Math.abs(rev!.val)));
      checks.push({
        id: nextId(),
        kind: "PF_CFADS_WATERFALL",
        sheetName: cfadsRep.ref.sheet,
        category: "CFADS Waterfall",
        title: `${pLabel} — CFADS Waterfall Identity (Rev − OpEx − Maint CapEx − Taxes === CFADS)`,
        expectedValue: computedCfads,
        actualValue: cfadsRep.val,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${pLabel}: Computed CFADS ${formatPfMoney(computedCfads, ccy)} vs Stated ${formatPfMoney(cfadsRep.val, ccy)}.`,
        refs: [rev!.ref, ...(opex ? [opex.ref] : []), ...(mCapex ? [mCapex.ref] : []), ...(taxes ? [taxes.ref] : []), cfadsRep.ref],
      });
    }

    const prin = best.principalSeries.get(col);
    const intr = best.interestSeries.get(col);
    const fees = best.debtFeesSeries.get(col);
    const dsRep = best.debtServiceSeries.get(col);
    const computedDs =
      prin !== undefined || intr !== undefined
        ? Math.abs(prin?.val ?? 0) + Math.abs(intr?.val ?? 0) + Math.abs(fees?.val ?? 0)
        : undefined;
    const canonicalDs = computedDs ?? (dsRep !== undefined ? Math.abs(dsRep.val) : undefined);
    if (canonicalDs !== undefined && canonicalDs > maxPeriodDebtService) maxPeriodDebtService = canonicalDs;
    if (canonicalCfads !== undefined) {
      const curNum = parseElapsedPeriodNumber(pLabel);
      const elapsedIdx =
        curNum !== undefined && firstParsedPeriodNum !== undefined && curNum >= firstParsedPeriodNum
          ? curNum - firstParsedPeriodNum + 1
          : pIdx + 1;
      cfadsStreamEntries.push({ elapsedIdx, cfads: canonicalCfads, debtService: canonicalDs ?? 0 });
    }

    if (computedDs !== undefined && dsRep !== undefined) {
      const dsAbs = Math.abs(dsRep.val);
      const diff = dsAbs - computedDs;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(computedDs, dsAbs));
      checks.push({
        id: nextId(),
        kind: "PF_DSCR_COVENANT",
        sheetName: best.sheetName,
        category: "Debt Service",
        title: `${pLabel} — Total Debt Service Footing (Principal + Cash Interest + Fees)`,
        expectedValue: computedDs,
        actualValue: dsAbs,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${pLabel}: Principal (${formatPfMoney(Math.abs(prin?.val ?? 0), ccy)}) + Interest (${formatPfMoney(Math.abs(intr?.val ?? 0), ccy)})${fees ? ` + Fees (${formatPfMoney(Math.abs(fees.val), ccy)})` : ""} = ${formatPfMoney(computedDs, ccy)} vs Stated ${formatPfMoney(dsAbs, ccy)}.`,
        refs: [...(prin ? [prin.ref] : []), ...(intr ? [intr.ref] : []), ...(fees ? [fees.ref] : []), dsRep.ref],
      });
    }

    const dscrRep = best.dscrSeries.get(col);
    const eqDist = best.equityDistSeries.get(col);
    let compDscr: number | undefined;
    let lockedUp = false;
    let inDefault = false;

    if (canonicalCfads !== undefined && canonicalDs !== undefined && canonicalDs > 0) {
      compDscr = canonicalCfads / canonicalDs;
      computedDscrs.push(compDscr);

      if (dscrRep !== undefined) {
        const diff = dscrRep.val - compDscr;
        const ok = Math.abs(diff) <= multTol;
        checks.push({
          id: nextId(),
          kind: "PF_DSCR_COVENANT",
          sheetName: best.sheetName,
          category: "DSCR Covenant",
          title: `${pLabel} — Period DSCR Proof (CFADS ÷ Total Debt Service)`,
          expectedValue: compDscr,
          actualValue: dscrRep.val,
          variance: diff,
          unit: "MULTIPLE",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          detail: `${pLabel}: CFADS (${formatPfMoney(canonicalCfads, ccy)}) ÷ Debt Service (${formatPfMoney(canonicalDs, ccy)}) = ${compDscr.toFixed(2)}× vs Stated ${dscrRep.val.toFixed(2)}×.`,
          refs: [...(cfadsRep ? [cfadsRep.ref] : []), ...(dsRep ? [dsRep.ref] : []), dscrRep.ref],
        });
      }

      if (compDscr < defaultThresholdX) {
        inDefault = true;
        lockedUp = true;
        defaultCount++;
        lockedUpCount++;
        checks.push({
          id: nextId(),
          kind: "PF_DSCR_COVENANT",
          sheetName: best.sheetName,
          category: "Event of Default",
          title: `${pLabel} — DSCR Event of Default Breach (${compDscr.toFixed(2)}× < ${defaultThresholdX.toFixed(2)}×)`,
          expectedValue: defaultThresholdX,
          actualValue: compDscr,
          variance: compDscr - defaultThresholdX,
          unit: "MULTIPLE",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `${pLabel} DSCR (${compDscr.toFixed(2)}×) breaches Event of Default covenant threshold (${defaultThresholdX.toFixed(2)}×).`,
          refs: [...(cfadsRep ? [cfadsRep.ref] : []), ...(dsRep ? [dsRep.ref] : []), ...(dscrRep ? [dscrRep.ref] : [])],
        });
      } else if (compDscr < lockupThresholdX) {
        lockedUp = true;
        lockedUpCount++;
        checks.push({
          id: nextId(),
          kind: "PF_DSCR_COVENANT",
          sheetName: best.sheetName,
          category: "Distribution Lock-Up",
          title: `${pLabel} — Cash Sweep / Distribution Lock-Up Trap (${compDscr.toFixed(2)}× < ${lockupThresholdX.toFixed(2)}×)`,
          expectedValue: lockupThresholdX,
          actualValue: compDscr,
          variance: compDscr - lockupThresholdX,
          unit: "MULTIPLE",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          detail: `${pLabel} DSCR (${compDscr.toFixed(2)}×) falls below Distribution Lock-Up threshold (${lockupThresholdX.toFixed(2)}×) — excess cash must be trapped/swept.`,
          refs: [...(cfadsRep ? [cfadsRep.ref] : []), ...(dsRep ? [dsRep.ref] : []), ...(dscrRep ? [dscrRep.ref] : [])],
        });
      }

      // RT126-02 & RT126-03: Catch BOTH positive and negative SPV outflow equity distributions during DSCR lock-up with tight covenant tolerance!
      const eqDistOutflow = eqDist !== undefined ? Math.abs(eqDist.val) : 0;
      if (lockedUp && eqDist !== undefined && eqDistOutflow > covenantMoneyTol(canonicalCfads)) {
        checks.push({
          id: nextId(),
          kind: "PF_DSCR_COVENANT",
          sheetName: eqDist.ref.sheet,
          category: "Lock-Up Breach",
          title: `${pLabel} — Prohibited Equity Distribution During DSCR Lock-Up (${formatPfMoney(eqDistOutflow, ccy)})`,
          expectedValue: 0,
          actualValue: eqDistOutflow,
          variance: eqDistOutflow,
          unit: "MONEY",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          detail: `${pLabel} distributes ${formatPfMoney(eqDistOutflow, ccy)} to sponsor equity despite DSCR (${compDscr.toFixed(2)}×) breaching the ${lockupThresholdX.toFixed(2)}× Distribution Lock-Up covenant!`,
          refs: [eqDist.ref, ...(dscrRep ? [dscrRep.ref] : [])],
        });
      }
    }

    periods.push({
      periodLabel: pLabel,
      col,
      revenue: rev?.val,
      opex: opex?.val,
      maintCapex: mCapex?.val,
      cashTaxes: taxes?.val,
      cfads: canonicalCfads,
      principal: prin?.val,
      interest: intr?.val,
      debtService: canonicalDs,
      dscrX: compDscr,
      equityDistribution: eqDist?.val,
      lockedUp,
      inDefault,
    });
  }

  baseMetrics.periodCount = periods.length;
  baseMetrics.lockedUpPeriodCount = lockedUpCount;
  baseMetrics.defaultPeriodCount = defaultCount;

  if (computedDscrs.length > 0) {
    const minDscr = Math.min(...computedDscrs);
    const avgDscr = computedDscrs.reduce((a, b) => a + b, 0) / computedDscrs.length;
    baseMetrics.minDscrX = minDscr;
    baseMetrics.avgDscrX = avgDscr;

    if (best.minDscrReported) {
      const diff = best.minDscrReported.val - minDscr;
      const ok = Math.abs(diff) <= multTol;
      checks.push({
        id: nextId(),
        kind: "PF_DSCR_COVENANT",
        sheetName: best.sheetName,
        category: "DSCR Covenant",
        title: "Minimum DSCR Summary Proof (min(Period DSCR))",
        expectedValue: minDscr,
        actualValue: best.minDscrReported.val,
        variance: diff,
        unit: "MULTIPLE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed Min DSCR across ${computedDscrs.length} periods = ${minDscr.toFixed(2)}× vs Stated ${best.minDscrReported.val.toFixed(2)}×.`,
        refs: [best.minDscrReported.ref],
      });
    }
    if (best.avgDscrReported) {
      const diff = best.avgDscrReported.val - avgDscr;
      const ok = Math.abs(diff) <= multTol;
      checks.push({
        id: nextId(),
        kind: "PF_DSCR_COVENANT",
        sheetName: best.sheetName,
        category: "DSCR Covenant",
        title: "Average DSCR Summary Proof (mean(Period DSCR))",
        expectedValue: avgDscr,
        actualValue: best.avgDscrReported.val,
        variance: diff,
        unit: "MULTIPLE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Computed Avg DSCR across ${computedDscrs.length} periods = ${avgDscr.toFixed(2)}× vs Stated ${best.avgDscrReported.val.toFixed(2)}×.`,
        refs: [best.avgDscrReported.ref],
      });
    }
  }

  // 2. Sources & Uses, Gearing, LLCR & PLCR Debt Sizing Proofs
  // RT126-13: Normalize negative liability-sign senior debt via Math.abs (with explicit warning) so LLCR/PLCR/Gearing proofs still execute!
  if (best.seniorProjectDebt && best.seniorProjectDebt.val < 0) {
    warnings.push(
      `Senior Project Debt (${best.seniorProjectDebt.ref.sheet}!${best.seniorProjectDebt.ref.address}) uses negative liability sign convention (${formatPfMoney(best.seniorProjectDebt.val, ccy)}); normalized to positive magnitude for sizing ratios.`,
    );
  }
  const debtAmt = best.seniorProjectDebt !== undefined ? Math.abs(best.seniorProjectDebt.val) : undefined;
  const taxEqAmt = best.taxEquityCommitment !== undefined ? Math.abs(best.taxEquityCommitment.val) : 0;
  const sponEqAmt = best.sponsorEquity !== undefined ? Math.abs(best.sponsorEquity.val) : 0;
  const projCost = best.totalProjectCost !== undefined ? Math.abs(best.totalProjectCost.val) : undefined;
  const debtRate = options?.discountRatePct !== undefined ? options.discountRatePct : best.debtInterestRatePct?.val;
  baseMetrics.totalProjectCost = projCost;
  baseMetrics.seniorProjectDebt = debtAmt;
  baseMetrics.taxEquityCommitment = best.taxEquityCommitment ? Math.abs(best.taxEquityCommitment.val) : undefined;
  baseMetrics.sponsorEquity = best.sponsorEquity ? Math.abs(best.sponsorEquity.val) : undefined;
  baseMetrics.debtInterestRatePct = debtRate;

  const hasEquitySource = Boolean(best.taxEquityCommitment || best.sponsorEquity);
  const hasSources = Boolean(best.seniorProjectDebt || hasEquitySource);
  const sumSources = (debtAmt ?? 0) + taxEqAmt + sponEqAmt;
  // RT126-14: Only fail Sources & Uses when an equity tranche was detected OR debt alone exceeds Total Project Cost (avoid false FAIL when equity uses custom label).
  if (hasSources && projCost !== undefined && projCost > 0) {
    if (hasEquitySource || (debtAmt ?? 0) > projCost + localMoneyTol(projCost)) {
      const diff = projCost - sumSources;
      const ok = Math.abs(diff) <= localMoneyTol(Math.max(projCost, sumSources));
      checks.push({
        id: nextId(),
        kind: "PF_LLCR_PLCR_SIZING",
        sheetName: best.totalProjectCost!.ref.sheet,
        category: "Sources & Uses",
        title: "Project Finance Sources & Uses Balance (Senior Debt + Tax Equity + Sponsor Equity === Project Cost)",
        expectedValue: sumSources,
        actualValue: projCost,
        variance: diff,
        unit: "MONEY",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `Sources (${formatPfMoney(sumSources, ccy)}) vs Total Project Cost (${formatPfMoney(projCost, ccy)}).`,
        refs: [
          ...(best.seniorProjectDebt ? [best.seniorProjectDebt.ref] : []),
          ...(best.taxEquityCommitment ? [best.taxEquityCommitment.ref] : []),
          ...(best.sponsorEquity ? [best.sponsorEquity.ref] : []),
          best.totalProjectCost!.ref,
        ],
      });
    } else if (debtAmt !== undefined && debtAmt < projCost) {
      warnings.push(
        `Sources & Uses footing skipped: Senior Debt (${formatPfMoney(debtAmt, ccy)}) and Total Project Cost (${formatPfMoney(projCost, ccy)}) found, but no Tax Equity or Sponsor/Common Equity row was matched.`,
      );
    }
  }

  const effCost = projCost ?? (hasSources && sumSources > 0 ? sumSources : undefined);
  if (debtAmt !== undefined && effCost !== undefined && effCost > 0) {
    const gearing = (debtAmt / effCost) * 100;
    baseMetrics.gearingPct = gearing;
    if (best.gearingReported) {
      const diff = best.gearingReported.val - gearing;
      const ok = Math.abs(diff) <= pctTol;
      checks.push({
        id: nextId(),
        kind: "PF_LLCR_PLCR_SIZING",
        sheetName: best.gearingReported.ref.sheet,
        category: "Debt Sizing",
        title: "Project Debt Gearing Proof (Senior Project Debt ÷ Total Project Cost)",
        expectedValue: gearing,
        actualValue: best.gearingReported.val,
        variance: diff,
        unit: "PCT",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `${formatPfMoney(debtAmt, ccy)} ÷ ${formatPfMoney(effCost, ccy)} = ${gearing.toFixed(1)}% vs Stated ${best.gearingReported.val.toFixed(1)}%.`,
        refs: [best.seniorProjectDebt!.ref, ...(best.totalProjectCost ? [best.totalProjectCost.ref] : []), best.gearingReported.ref],
      });
    }
  }

  // RT126-06: Compute period-frequency-aware, gap-aware loan-life NPV of CFADS (debtService > 0) & allow 0% discount rate!
  const loanLifeEntries = cfadsStreamEntries.filter((e) => e.debtService > 0);
  const effectiveLoanEntries = loanLifeEntries.length >= 2 ? loanLifeEntries : cfadsStreamEntries;
  const periodicRate = debtRate !== undefined && debtRate >= 0 ? debtRate / (100 * periodsPerYear) : undefined;
  const streamNpv =
    periodicRate !== undefined && effectiveLoanEntries.length >= 2
      ? effectiveLoanEntries.reduce(
          (acc, e) => acc + (periodicRate === 0 ? e.cfads : e.cfads / Math.pow(1 + periodicRate, e.elapsedIdx)),
          0,
        )
      : undefined;
  const effNpvLoan = best.npvCfadsLoanLife?.val ?? streamNpv;
  const effNpvProj = best.npvCfadsProjectLife?.val;
  baseMetrics.npvCfadsLoanLife = effNpvLoan;
  baseMetrics.npvCfadsProjectLife = effNpvProj;

  let compLlcr: number | undefined;
  if (effNpvLoan !== undefined && debtAmt !== undefined && debtAmt > 0) {
    compLlcr = effNpvLoan / debtAmt;
    baseMetrics.llcrX = compLlcr;
    if (best.llcrReported) {
      const diff = best.llcrReported.val - compLlcr;
      const ok = Math.abs(diff) <= multTol;
      checks.push({
        id: nextId(),
        kind: "PF_LLCR_PLCR_SIZING",
        sheetName: best.sheetName,
        category: "LLCR / PLCR",
        title: "Loan Life Coverage Ratio (LLCR) Proof (NPV of Loan-Life CFADS ÷ Senior Debt)",
        expectedValue: compLlcr,
        actualValue: best.llcrReported.val,
        variance: diff,
        unit: "MULTIPLE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `NPV Loan-Life CFADS (${formatPfMoney(effNpvLoan, ccy)}) ÷ Senior Debt (${formatPfMoney(debtAmt, ccy)}) = ${compLlcr.toFixed(2)}× vs Stated ${best.llcrReported.val.toFixed(2)}×.`,
        refs: [...(best.npvCfadsLoanLife ? [best.npvCfadsLoanLife.ref] : []), best.seniorProjectDebt!.ref, best.llcrReported.ref],
      });
    }
    if (compLlcr < 1.25) {
      checks.push({
        id: nextId(),
        kind: "PF_LLCR_PLCR_SIZING",
        sheetName: best.sheetName,
        category: "LLCR / PLCR",
        title: `Thin Loan Life Coverage Watch (LLCR ${compLlcr.toFixed(2)}× < 1.25×)`,
        expectedValue: 1.25,
        actualValue: compLlcr,
        variance: compLlcr - 1.25,
        unit: "MULTIPLE",
        currency: ccy,
        status: "WARNING",
        severity: "AMBER",
        detail: `LLCR (${compLlcr.toFixed(2)}×) falls below standard institutional project-finance threshold (1.25×).`,
        refs: [...(best.llcrReported ? [best.llcrReported.ref] : []), best.seniorProjectDebt!.ref],
      });
    }
  } else if (best.llcrReported) {
    baseMetrics.llcrX = best.llcrReported.val;
  }

  let compPlcr: number | undefined;
  if (effNpvProj !== undefined && debtAmt !== undefined && debtAmt > 0) {
    compPlcr = effNpvProj / debtAmt;
    baseMetrics.plcrX = compPlcr;
    if (best.plcrReported) {
      const diff = best.plcrReported.val - compPlcr;
      const ok = Math.abs(diff) <= multTol;
      checks.push({
        id: nextId(),
        kind: "PF_LLCR_PLCR_SIZING",
        sheetName: best.sheetName,
        category: "LLCR / PLCR",
        title: "Project Life Coverage Ratio (PLCR) Proof (NPV of Project-Life CFADS ÷ Senior Debt)",
        expectedValue: compPlcr,
        actualValue: best.plcrReported.val,
        variance: diff,
        unit: "MULTIPLE",
        currency: ccy,
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        detail: `NPV Project-Life CFADS (${formatPfMoney(effNpvProj, ccy)}) ÷ Senior Debt (${formatPfMoney(debtAmt, ccy)}) = ${compPlcr.toFixed(2)}× vs Stated ${best.plcrReported.val.toFixed(2)}×.`,
        refs: [best.npvCfadsProjectLife!.ref, best.seniorProjectDebt!.ref, best.plcrReported.ref],
      });
    }
  } else if (best.plcrReported) {
    baseMetrics.plcrX = best.plcrReported.val;
  }

  const effLlcrForTail = compLlcr ?? best.llcrReported?.val;
  const effPlcrForTail = compPlcr ?? best.plcrReported?.val;
  if (effLlcrForTail !== undefined && effPlcrForTail !== undefined) {
    const tailOk = effPlcrForTail + multTol >= effLlcrForTail;
    checks.push({
      id: nextId(),
      kind: "PF_LLCR_PLCR_SIZING",
      sheetName: best.sheetName,
      category: "LLCR / PLCR",
      title: "Project Tail Coverage Consistency (PLCR >= LLCR)",
      expectedValue: effLlcrForTail,
      actualValue: effPlcrForTail,
      variance: effPlcrForTail - effLlcrForTail,
      unit: "MULTIPLE",
      currency: ccy,
      status: tailOk ? "PASS" : "FAIL",
      severity: tailOk ? "GREEN" : "RED",
      detail: `PLCR (${effPlcrForTail.toFixed(2)}×) vs LLCR (${effLlcrForTail.toFixed(2)}×) — merchant/contracted tail implies ${((effPlcrForTail - effLlcrForTail)).toFixed(2)}× incremental coverage.`,
      refs: [...(best.plcrReported ? [best.plcrReported.ref] : []), ...(best.llcrReported ? [best.llcrReported.ref] : [])],
    });
  }

  // 3. DSRA Funding Adequacy & Tax Equity Partnership Flip Proofs
  const dsraBal = best.dsraBalance?.val;
  // RT126-22: Scale inferred 6-month DSRA fallback by period frequency (periodsPerYear * 0.5 * maxPeriodDebtService) and label explicitly!
  const dsraInferred = !best.dsraRequired && maxPeriodDebtService > 0 && best.dsraBalance !== undefined;
  const dsraReq = best.dsraRequired?.val ?? (dsraInferred ? maxPeriodDebtService * periodsPerYear * 0.5 : undefined);
  baseMetrics.dsraBalance = dsraBal;
  baseMetrics.dsraRequired = dsraReq;

  if (dsraBal !== undefined && dsraReq !== undefined) {
    const diff = dsraBal - dsraReq;
    // RT126-03: Tight covenantMoneyTol for DSRA shortfall so sub-0.25% / $1M shortfalls are NEVER silently pardoned!
    const ok = diff + covenantMoneyTol(dsraReq) >= 0;
    checks.push({
      id: nextId(),
      kind: "PF_DSRA_TAX_EQUITY",
      sheetName: best.dsraBalance!.ref.sheet,
      category: "DSRA Reserve",
      title: "Debt Service Reserve Account (DSRA) Funding Adequacy (Funded >= Required)",
      expectedValue: dsraReq,
      actualValue: dsraBal,
      variance: diff,
      unit: "MONEY",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Funded DSRA (${formatPfMoney(dsraBal, ccy)}) vs ${dsraInferred ? "Inferred 6-Month DSRA Requirement" : "Required DSRA"} (${formatPfMoney(dsraReq, ccy)})${!ok ? " — DSRA funding shortfall!" : "."}`,
      refs: [best.dsraBalance!.ref, ...(best.dsraRequired ? [best.dsraRequired.ref] : [])],
    });
  }

  baseMetrics.preFlipTaxEquityPct = best.preFlipTaxEquityPct?.val;
  baseMetrics.preFlipSponsorPct = best.preFlipSponsorPct?.val;
  baseMetrics.postFlipTaxEquityPct = best.postFlipTaxEquityPct?.val;
  baseMetrics.postFlipSponsorPct = best.postFlipSponsorPct?.val;
  baseMetrics.taxEquityTargetIrrPct = best.taxEquityTargetIrrPct?.val;

  // RT126-13: Require BOTH sum === 100% AND each partner allocation within [0%, 100%]!
  if (best.preFlipTaxEquityPct && best.preFlipSponsorPct) {
    const te = best.preFlipTaxEquityPct.val;
    const sp = best.preFlipSponsorPct.val;
    const preSum = te + sp;
    const inBounds = te >= -pctTol && te <= 100 + pctTol && sp >= -pctTol && sp <= 100 + pctTol;
    const ok = inBounds && Math.abs(preSum - 100) <= pctTol;
    checks.push({
      id: nextId(),
      kind: "PF_DSRA_TAX_EQUITY",
      sheetName: best.preFlipTaxEquityPct.ref.sheet,
      category: "Tax Equity Flip",
      title: "Pre-Flip Partnership Allocation Footing (Tax Equity % + Sponsor % === 100.0%)",
      expectedValue: 100,
      actualValue: preSum,
      variance: preSum - 100,
      unit: "PCT",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Pre-Flip Tax Equity (${te.toFixed(1)}%) + Sponsor (${sp.toFixed(1)}%) = ${preSum.toFixed(1)}% vs 100.0%${!inBounds ? " — out-of-bounds partner allocation (<0% or >100%)!" : "."}`,
      refs: [best.preFlipTaxEquityPct.ref, best.preFlipSponsorPct.ref],
    });
  }

  if (best.postFlipTaxEquityPct && best.postFlipSponsorPct) {
    const te = best.postFlipTaxEquityPct.val;
    const sp = best.postFlipSponsorPct.val;
    const postSum = te + sp;
    const inBounds = te >= -pctTol && te <= 100 + pctTol && sp >= -pctTol && sp <= 100 + pctTol;
    const ok = inBounds && Math.abs(postSum - 100) <= pctTol;
    checks.push({
      id: nextId(),
      kind: "PF_DSRA_TAX_EQUITY",
      sheetName: best.postFlipTaxEquityPct.ref.sheet,
      category: "Tax Equity Flip",
      title: "Post-Flip Partnership Allocation Footing (Tax Equity % + Sponsor % === 100.0%)",
      expectedValue: 100,
      actualValue: postSum,
      variance: postSum - 100,
      unit: "PCT",
      currency: ccy,
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      detail: `Post-Flip Tax Equity (${te.toFixed(1)}%) + Sponsor (${sp.toFixed(1)}%) = ${postSum.toFixed(1)}% vs 100.0%${!inBounds ? " — out-of-bounds partner allocation (<0% or >100%)!" : "."}`,
      refs: [best.postFlipTaxEquityPct.ref, best.postFlipSponsorPct.ref],
    });
  }

  if (checks.length === 0) {
    return {
      engine: "Crossfoot Project Finance, Debt Sizing (DSCR / LLCR / PLCR), Lock-Up & Tax Equity Flip Audit Engine",
      version: CROSSFOOT_VERSION,
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      metrics: baseMetrics,
      periods,
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No verifiable Project Finance CFADS, DSCR, LLCR/PLCR, DSRA, or Tax Equity Flip proofs could be executed."],
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ProjectFinanceReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const rawScore = Math.max(0, Math.min(100, Math.round(100 - failCount * 22 - warningCount * 7)));
  const pfGrade: ProjectFinanceMetrics["pfGrade"] =
    rawScore >= 97 ? "A+" : rawScore >= 90 ? "A" : rawScore >= 80 ? "B" : rawScore >= 70 ? "C" : rawScore >= 60 ? "D" : "F";
  baseMetrics.pfScore = rawScore;
  baseMetrics.pfGrade = pfGrade;

  return {
    engine: "Crossfoot Project Finance, Debt Sizing (DSCR / LLCR / PLCR), Lock-Up & Tax Equity Flip Audit Engine",
    version: CROSSFOOT_VERSION,
    sourceName,
    evaluatedAtIso,
    overallStatus,
    metrics: baseMetrics,
    periods,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function renderProjectFinanceMarkdown(
  report: ProjectFinanceReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency;
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Project Finance, Debt Sizing (DSCR / LLCR / PLCR) & Tax Equity Flip Audit Memo");
  lines.push("");
  lines.push(`- **Project / Asset Model:** ${escMd(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Model Horizon / Period:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy || engagement?.reviewer) {
    lines.push(`- **Prepared By / Reviewer:** ${escMd(engagement?.preparedBy ?? "—")} / ${escMd(engagement?.reviewer ?? "—")}`);
  }
  lines.push(`- **Project Finance Score:** **${m.pfScore}/100 (Grade ${m.pfGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(
    `- **Key Metrics:** Min DSCR ${m.minDscrX !== undefined ? `${m.minDscrX.toFixed(2)}×` : "—"} · LLCR ${m.llcrX !== undefined ? `${m.llcrX.toFixed(2)}×` : "—"} · PLCR ${m.plcrX !== undefined ? `${m.plcrX.toFixed(2)}×` : "—"} · Senior Debt ${m.seniorProjectDebt !== undefined ? formatPfMoney(m.seniorProjectDebt, ccy) : "—"} · Gearing ${m.gearingPct !== undefined ? `${m.gearingPct.toFixed(1)}%` : "—"}`,
  );
  lines.push("");

  if (report.checks.length > 0) {
    lines.push("## Project Finance CFADS, DSCR, LLCR / PLCR, DSRA & Tax Equity Flip Checks");
    lines.push("| ID | Category | Check | Expected | Actual | Variance | Status | Detail |");
    lines.push("| --- | --- | --- | ---: | ---: | ---: | :---: | --- |");
    const fmt = (v: number | undefined, u: PfAuditCheck["unit"], c: string, isVar: boolean) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      // RT126-22: Snap sub-display negative zero so markdown NEVER prints "-0.00×" or "-0.00 pp"!
      const cleanV = Math.abs(v) < 0.005 && u !== "MONEY" ? 0 : Math.abs(v) < 1e-6 ? 0 : v;
      const sgn = isVar && cleanV > 0.0049 ? "+" : "";
      if (u === "PCT") return isVar ? `${sgn}${cleanV.toFixed(2)} pp` : `${cleanV.toFixed(2)}%`;
      if (u === "MULTIPLE") return `${sgn}${cleanV.toFixed(2)}×`;
      return `${sgn}${formatPfMoney(cleanV, c)}`;
    };
    for (const c of report.checks) {
      lines.push(
        `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency, false))} | ${escMd(fmt(c.variance, c.unit, c.currency, true))} | **${c.status === "WARNING" ? "WATCH" : c.status}** | ${escMd(c.detail)} |`,
      );
    }
    lines.push("");
  }

  if (report.periods.length > 0) {
    lines.push("## Multi-Period CFADS, Debt Service & DSCR Schedule");
    lines.push("| Period | CFADS | Total Debt Service | DSCR | Equity Distribution | Covenant Status |");
    lines.push("| --- | ---: | ---: | ---: | ---: | :---: |");
    for (const p of report.periods) {
      const st = p.inDefault ? "**DEFAULT**" : p.lockedUp ? "**LOCK-UP**" : "PASS";
      lines.push(
        `| ${escMd(p.periodLabel)} | ${p.cfads !== undefined ? escMd(formatPfMoney(p.cfads, ccy)) : "—"} | ${p.debtService !== undefined ? escMd(formatPfMoney(p.debtService, ccy)) : "—"} | ${p.dscrX !== undefined ? `${p.dscrX.toFixed(2)}×` : "—"} | ${p.equityDistribution !== undefined ? escMd(formatPfMoney(p.equityDistribution, ccy)) : "—"} | ${st} |`,
      );
    }
    lines.push("");
  }

  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic Project Finance, DSCR/LLCR/PLCR & Tax Equity Flip verifier)._`);
  return lines.join("\n");
}
