/**
 * Crossfoot v12.5.0 (100-Pillar IC Deal-Room [100×1%=100% EXACT!!] · 1,380 Canonical Functions!)
 * Platform Super-Engine: Institutional 13-Week Direct Cash Flow (TWCF), Liquidity Runway,
 * Revolver Headroom & Going-Concern (ASC 205-40) Stress Engine
 *
 * Hardened against Round 115 Independent Staff Red-Team Audit (RT115-01..RT115-23):
 *  1. LIQ_CASH_ROLLFORWARD       — Net Op CF === Receipts − Disbursements + Beg + Net Op CF + Financing = End + Consecutive Carryforward
 *  2. LIQ_RECEIPTS_FOOT          — Operating Cash Receipts Sub-Lines Footing to Total Operating Receipts
 *  3. LIQ_DISBURSEMENTS_FOOT     — Operating Cash Disbursements Sub-Lines Footing (section-aware + table-level sign convention!)
 *  4. LIQ_REVOLVER_AVAILABILITY  — ABL Availability = min(Commitment, Borrowing Base) − Drawn − LCs − Availability Block (flags Overadvance!) & Total Liquidity
 *  5. LIQ_MIN_CASH_COVENANT      — Minimum Cash / Minimum Liquidity Covenants (0-floor & NaN-safe + override disclosure)
 *  6. LIQ_ZERO_CASH_RUNWAY       — True Liquidity Burn (never masked by revolver draws!) + Operating Burn Warning + Explicit `isCashGenerative`
 *  7. LIQ_STRESS_GOING_CONCERN   — ASC 205-40 Downside (-15%) & Severe (-25%) Stress vs Per-Period Covenants
 *  8. LIQ_AP_OVERHANG_STRETCH    — Past-Due AP Overhang (0-safe, no 999% sentinel) & Material Debt Maturity Wall
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type LiquidityCheckKind =
  | "LIQ_CASH_ROLLFORWARD"
  | "LIQ_RECEIPTS_FOOT"
  | "LIQ_DISBURSEMENTS_FOOT"
  | "LIQ_REVOLVER_AVAILABILITY"
  | "LIQ_MIN_CASH_COVENANT"
  | "LIQ_ZERO_CASH_RUNWAY"
  | "LIQ_STRESS_GOING_CONCERN"
  | "LIQ_AP_OVERHANG_STRETCH"
  | "LIQ_EVAL_ERROR";

export interface LiquidityAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface LiquidityAuditCheck {
  id: string;
  kind: LiquidityCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "WEEKS" | "RATIO";
  refs: LiquidityAuditRef[];
}

export interface LiquidityPeriodSnapshot {
  sheetName: string;
  period: string;
  currency: string;
  cadence: "WEEKLY" | "MONTHLY";
  seqStep: number;
  isEpochDay?: boolean;
  beginningCash?: number;
  totalReceipts?: number;
  receiptSubLinesSum?: number;
  totalDisbursements?: number;
  disbursementSubLinesSum?: number;
  netOperatingCashFlow?: number;
  financingCashFlow?: number;
  debtServiceMaturity?: number;
  endingCash?: number;
  impliedEndingCash?: number;
  revolverCommitment?: number;
  borrowingBase?: number;
  revolverDrawn?: number;
  lettersOfCredit?: number;
  availabilityBlock?: number;
  revolverAvailability?: number;
  totalLiquidity?: number;
  minCashCovenant?: number;
  minLiquidityCovenant?: number;
  pastDueAp?: number;
  stressDownside15Liquidity?: number;
  stressSevere25Liquidity?: number;
}

export interface LiquidityAuditMetrics {
  periodCount: number;
  cadence: "WEEKLY" | "MONTHLY";
  currency: string;
  startingCash?: number;
  endingHorizonCash?: number;
  minEndingCash?: number;
  minEndingCashPeriod?: string;
  minTotalLiquidity?: number;
  minTotalLiquidityPeriod?: string;
  zeroCashPeriod?: string;
  zeroLiquidityPeriod?: string;
  avgPeriodicNetBurn?: number;
  avgOperatingBurn?: number;
  isCashGenerative: boolean;
  impliedRunwayPeriods?: number;
  downside15MinLiquidity?: number;
  severe25MinLiquidity?: number;
  covenantBreachCount: number;
  goingConcernRisk: "LOW" | "ELEVATED" | "HIGH" | "CRITICAL" | "N/A";
  liquidityScore: number;
  liquidityGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface LiquidityRunwayReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LiquidityAuditMetrics;
  schedule: LiquidityPeriodSnapshot[];
  checks: LiquidityAuditCheck[];
  warnings: string[];
}

export interface LiquidityAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface LiquidityAuditOptions {
  currency?: string;
  materiality?: number;
  minCashCovenant?: number;
  minLiquidityCovenant?: number;
}

type LiqFieldKey =
  | "BEG_CASH"
  | "TOTAL_RECEIPTS"
  | "RECEIPT_SUB"
  | "TOTAL_DISB"
  | "DISB_SUB"
  | "NET_OP_CF"
  | "FINANCING_CF"
  | "DEBT_MATURITY"
  | "END_CASH"
  | "REV_COMMIT"
  | "BORROWING_BASE"
  | "REV_DRAWN"
  | "LC_USAGE"
  | "AVAIL_BLOCK"
  | "REV_AVAIL"
  | "TOTAL_LIQ"
  | "MIN_CASH_COV"
  | "MIN_LIQ_COV"
  | "PAST_DUE_AP";

interface LiqRawEntry {
  value: number;
  rawSign: number;
  ref: LiquidityAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs: LiquidityAuditRef[];
}

interface ParsedLiquidityTable {
  sheetName: string;
  currency: string;
  cadence: "WEEKLY" | "MONTHLY";
  moneyScale: number;
  parseWarnings: string[];
  mixedCurrencies?: string[];
  periods: Array<{
    period: string;
    cadence: "WEEKLY" | "MONTHLY";
    seqStep: number;
    isEpochDay: boolean;
    fields: Map<LiqFieldKey, LiqRawEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: LiquidityAuditRef }>;
  }>;
}

export function formatLiquidityCurrencySymbol(ccy: string): string {
  const c = (ccy || "USD").toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY") return "¥";
  if (c === "CAD") return "C$";
  if (c === "AUD") return "A$";
  if (c === "CHF") return "CHF ";
  if (c === "HKD") return "HK$";
  if (c === "INR") return "₹";
  return `${c} `;
}

export function formatLiquidityMoney(val: number, ccy = "USD"): string {
  const sym = formatLiquidityCurrencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function detectCurrency(text: string): string | undefined {
  if (/\bus\$|\busd\b/i.test(text)) return "USD";
  if (/\bc\$|\bcad\b/i.test(text)) return "CAD";
  if (/\ba\$|\baud\b/i.test(text)) return "AUD";
  if (/\bhk\$|\bhkd\b/i.test(text)) return "HKD";
  if (/\beur\b|€/i.test(text)) return "EUR";
  if (/\bgbp\b|£/i.test(text)) return "GBP";
  if (/\bchf\b/i.test(text)) return "CHF";
  if (/\binr\b|₹/i.test(text)) return "INR";
  if (/\bjpy\b|¥/i.test(text)) return "JPY";
  if (/(?:^|[\s(])\$(?=\s*(?:in\b|millions?|billions?|thousands?|mm\b|mn\b|bn\b|m\b|b\b|k\b|\d))/i.test(text)) return "USD";
  return undefined;
}

function detectScale(text: string): number | undefined {
  const parenClauses = [...text.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      const cl = part.replace(/\bexcept\s+per\s+[^;,)]+/gi, "").trim();
      if (!cl || /\bper\s+share\b/i.test(cl)) continue;
      if (/\b(?:billions?|bn)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*b\b|\bbn?\s*[$€£¥₹]/i.test(cl)) return 1e9;
      if (/\b(?:millions?|mm|mn)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*m\b|\b(?:m|mm|mn)\s*[$€£¥₹]/i.test(cl)) return 1e6;
      if (/\b(?:thousands?|000s?)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*k\b|\bk\s*[$€£¥₹]/i.test(cl)) return 1e3;
    }
  }
  const cleaned = text.replace(/\bexcept\s+per\s+[^;,)\n]+/gi, "");
  if (!/\bper\s+share\b/i.test(cleaned)) {
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|hkd|inr)?\s*(?:billions?|bn|b)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:billions?|bn)\b/i.test(cleaned)) return 1e9;
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|hkd|inr)?\s*(?:millions?|mm|mn|m)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:millions?|mm|mn)\b/i.test(cleaned)) return 1e6;
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|hkd|inr)?\s*(?:thousands?|000s?|k)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:thousands?|000s?)\b/i.test(cleaned)) return 1e3;
  }
  return undefined;
}

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

// RT115-09: Handle negative currency-prefixed strings like -$5.0, -€3.5M, -C$2.0, ($5.0) cleanly!
function parseNumericToken(raw: string, euLocale = false): { value: number; hasInlineMult: boolean; ccy?: string } | null {
  const s0 = raw.trim();
  if (!s0 || s0 === "-" || s0 === "—" || s0 === "–" || /^n\/?a$/i.test(s0) || isErrorToken(s0)) return null;
  if (s0.endsWith("%")) return null;
  const ccy = detectCurrency(s0);
  const ccyRe = /^(?:US\$|C\$|A\$|HK\$|CHF|EUR|GBP|JPY|INR|CAD|AUD|USD|[$€£¥₹])\s*/i;
  let s = s0;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  s = s.replace(ccyRe, "");
  if (s.startsWith("-")) {
    neg = !neg;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
  }
  s = s.replace(ccyRe, "");
  let mult = 1;
  let hasInlineMult = false;
  const mMatch = s.match(/^([0-9.,\s]+)\s*(bn|b|mm|mn|m|k)\b$/i);
  if (mMatch) {
    s = mMatch[1]!.trim();
    const u = mMatch[2]!.toLowerCase();
    hasInlineMult = true;
    if (u === "b" || u === "bn") mult = 1e9;
    else if (u === "m" || u === "mm" || u === "mn") mult = 1e6;
    else if (u === "k") mult = 1e3;
  }
  s = s.replace(/\s+/g, "");
  if (!/^[0-9.,]+$/.test(s)) return null;
  if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) s = s.replace(/\./g, "").replace(",", ".");
  else if (euLocale) {
    if (s.includes(",") && s.includes(".")) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
    else if (s.includes(",")) s = /^\d{1,3}(?:,\d{3})+$/.test(s) ? s.replace(/,/g, "") : s.replace(",", ".");
    else if (/^\d{1,3}(?:\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");
  } else {
    if (s.includes(",") && s.includes(".")) s = s.lastIndexOf(",") > s.lastIndexOf(".") ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");
    else if (s.includes(",")) s = /^\d+,\d{1,2}$/.test(s) && !/^\d{1,3},\d{3}$/.test(s) ? s.replace(",", ".") : s.replace(/,/g, "");
  }
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  return { value: (neg ? -1 : 1) * num * mult, hasInlineMult, ccy };
}

const MONTH_MAP: Record<string, number> = {
  jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
  jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
};

function parseDateTokenToEpoch(token: string, euLocale = false): { label: string; epochDay: number } | null {
  const t = token.trim();
  const iso = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) {
    const y = Number(iso[1]), m = Number(iso[2]), d = Number(iso[3]);
    if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const mm = String(m).padStart(2, "0");
      const dd = String(d).padStart(2, "0");
      return { label: `${y}-${mm}-${dd}`, epochDay: Math.floor(Date.UTC(y, m - 1, d) / 86400000) };
    }
  }
  const slash = t.match(/^(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?$/);
  if (slash) {
    const a = Number(slash[1]), b = Number(slash[2]);
    let y = slash[3] ? Number(slash[3]) : 2026;
    if (y < 100) y += 2000;
    const isDayFirst = a > 12 || (euLocale && b <= 12);
    const m = isDayFirst ? b : a;
    const d = isDayFirst ? a : b;
    if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      const mm = String(m).padStart(2, "0");
      const dd = String(d).padStart(2, "0");
      return { label: slash[3] ? `${y}-${mm}-${dd}` : `${mm}/${dd}`, epochDay: Math.floor(Date.UTC(y, m - 1, d) / 86400000) };
    }
  }
  const monDay = t.match(/^(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\s+(\d{1,2})(?:,?\s+(\d{2,4}))?$/i);
  if (monDay) {
    const m = MONTH_MAP[monDay[1]!.toLowerCase().slice(0, 3)];
    const d = Number(monDay[2]);
    let y = monDay[3] ? Number(monDay[3]) : 2026;
    if (y < 100) y += 2000;
    if (m && y >= 1990 && y <= 2100 && d >= 1 && d <= 31) {
      const mm = String(m).padStart(2, "0");
      const dd = String(d).padStart(2, "0");
      return { label: monDay[3] ? `${y}-${mm}-${dd}` : `${mm}/${dd}`, epochDay: Math.floor(Date.UTC(y, m - 1, d) / 86400000) };
    }
  }
  return null;
}

// RT115-04, RT115-12 & RT115-14: Support Excel serial dates, Act/Fcst prefixes, paren/newline headers, WE canonical epoch-days & EU DD/MM/YYYY!
function detectLiquidityPeriod(
  raw: string,
  colOrderIdx: number,
  opts: { isDateFmt?: boolean; numVal?: number; euLocale?: boolean } = {},
): {
  label: string;
  cadence: "WEEKLY" | "MONTHLY";
  seqStep: number;
  isEpochDay: boolean;
} | null {
  if (opts.isDateFmt && opts.numVal !== undefined && Number.isFinite(opts.numVal) && opts.numVal >= 32874 && opts.numVal <= 73415) {
    const utcMs = Date.UTC(1899, 11, 30) + Math.floor(opts.numVal) * 86400000;
    const dt = new Date(utcMs);
    const y = dt.getUTCFullYear();
    const m = String(dt.getUTCMonth() + 1).padStart(2, "0");
    const d = String(dt.getUTCDate()).padStart(2, "0");
    return { label: `${y}-${m}-${d}`, cadence: "WEEKLY", seqStep: Math.floor(utcMs / 86400000), isEpochDay: true };
  }

  const s = raw.trim().replace(/[\r\n]+/g, " ").replace(/\s+/g, " ");
  if (!s || s.length > 56) return null;
  if (/\b(?:total|sum|13-?week\s+total|cumulative|ytd|avg|average|min|max|var(?:iance)?|vs\.?|change|%|bps|notes?)\b/i.test(s)) return null;

  // Strip optional leading/trailing Act/Actual/Fcst/Forecast/Est/Proj tags (e.g., "Act W1", "Fcst W2", "W1 (Act)", "W1 Actual")
  const stripped = s
    .replace(/^(?:Act(?:ual)?\.?|Fcst\.?|Forecast|Est\.?|Proj(?:ected)?\.?)\s+/i, "")
    .replace(/\s*\((?:Act(?:ual)?\.?|Fcst\.?|Forecast|Est\.?|Proj\.?|[AEFP])\)\s*$/i, "")
    .trim();

  // Week N / W1..W53 (including "W1 1/10" multi-line header collapsed to space)
  const wk = stripped.match(/^(?:W|Wk\.?|Week)\s*#?(\d{1,2})(?:\s*(?:[AEFP]|Act(?:ual)?\.?|Fcst\.?|Forecast|Est\.?|Proj\.?))?(?:\s+\d{1,2}[/-]\d{1,2}(?:[/-]\d{2,4})?)?$/i);
  if (wk) {
    const n = Number(wk[1]);
    if (n >= 1 && n <= 53) return { label: `W${n}`, cadence: "WEEKLY", seqStep: n, isEpochDay: false };
  }

  // Week Ending dates -> parse canonical epoch-day so multi-sheet sorting is ALWAYS chronologically exact (RT115-12)!
  const we = stripped.match(/^(?:W\/?E|Week\s+End(?:ing|ed)?)\s+(.+)$/i);
  if (we) {
    const parsedDt = parseDateTokenToEpoch(we[1]!, opts.euLocale);
    if (parsedDt) return { label: `WE ${parsedDt.label}`, cadence: "WEEKLY", seqStep: parsedDt.epochDay, isEpochDay: true };
    return { label: `WE ${we[1]!.trim()}`, cadence: "WEEKLY", seqStep: colOrderIdx + 1, isEpochDay: false };
  }

  // Explicit ISO/US/EU date headers (2026-01-09, 01/09/2026, 16/01/2026)
  if (/^\d{4}-\d{1,2}-\d{1,2}$/.test(stripped) || /^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/.test(stripped)) {
    const parsedDt = parseDateTokenToEpoch(stripped, opts.euLocale);
    if (parsedDt) return { label: parsedDt.label, cadence: "WEEKLY", seqStep: parsedDt.epochDay, isEpochDay: true };
  }

  // Monthly: M1..M36 / Month 1..36
  const moNum = stripped.match(/^(?:M|Mo\.?|Month)\s*#?(\d{1,2})(?:\s*[AEFP])?$/i);
  if (moNum) {
    const n = Number(moNum[1]);
    if (n >= 1 && n <= 36) return { label: `M${n}`, cadence: "MONTHLY", seqStep: n, isEpochDay: false };
  }

  // Month Name (+ optional Year): "Jan 2026", "Jan-26", "January 2026", "Feb"
  const moYr = stripped.match(/^(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)(?:[\s'-]+(\d{2,4}))?(?:\s*[AEFP])?$/i);
  if (moYr) {
    const mKey = moYr[1]!.toLowerCase().slice(0, 3);
    const mIdx = MONTH_MAP[mKey];
    if (mIdx) {
      let yr = moYr[2] ? Number(moYr[2]) : 2026;
      if (yr < 100) yr += 2000;
      if (yr >= 1990 && yr <= 2100) {
        const capM = mKey[0]!.toUpperCase() + mKey.slice(1);
        return { label: moYr[2] ? `${capM} ${yr}` : capM, cadence: "MONTHLY", seqStep: moYr[2] ? yr * 12 + (mIdx - 1) : mIdx, isEpochDay: false };
      }
    }
  }

  return null;
}

function classifyLiquidityRow(
  rawLabel: string,
  ctx: { seenTotalDisb?: boolean } = {},
): { key: LiqFieldKey; priority: number; additive?: boolean } | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 140) return null;
  if (/%|\b(?:margin|ratio|growth|yoy|wow|mom|bps|days|dso|dpo|weeks?\s+of|rate|yield|multiple)\b/i.test(low)) return null;

  // Covenants & Availability Blocks (check before general cash/revolver balances!)
  if (/\b(?:min(?:imum)?\s+(?:unrestricted\s+)?cash(?:\s+covenant|\s+requirement|\s+threshold|\s+floor)?|cash\s+covenant)\b/i.test(low)) {
    return { key: "MIN_CASH_COV", priority: 5 };
  }
  if (/\b(?:min(?:imum)?\s+(?:total\s+)?liquidity(?:\s+covenant|\s+requirement|\s+threshold|\s+floor)?|liquidity\s+covenant)\b/i.test(low)) {
    return { key: "MIN_LIQ_COV", priority: 5 };
  }
  if (/\b(?:availability\s+block|min(?:imum)?\s+excess\s+availability(?:\s+reserve)?|springing\s+fccr\s+block|abl\s+reserves?|borrowing\s+base\s+reserves?)\b/i.test(low)) {
    return { key: "AVAIL_BLOCK", priority: 5 };
  }

  // Beginning / Ending Cash
  if (/\b(?:beg(?:inning)?\.?\s+(?:unrestricted\s+)?cash|opening\s+cash(?:\s+balance)?|cash\s+at\s+beginning)\b/i.test(low)) {
    return { key: "BEG_CASH", priority: 5 };
  }
  if (/\b(?:end(?:ing)?\.?\s+(?:unrestricted\s+)?cash|closing\s+cash(?:\s+balance)?|cash\s+at\s+end|ending\s+book\s+cash)\b/i.test(low)) {
    return { key: "END_CASH", priority: 5 };
  }

  // Total Receipts vs Receipt Sub-Lines (RT115-14 expanded!)
  if (/\b(?:total\s+(?:operating\s+|cash\s+)?receipts|total\s+cash\s+inflows?)\b/i.test(low) || /^\s*(?:operating\s+)?(?:cash\s+)?receipts\s*(?:\([^)]*\))?$/i.test(low)) {
    return { key: "TOTAL_RECEIPTS", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:customer\s+(?:collections?|receipts?)|a\/?r\s+collections?|accounts\s+receivable\s+collections?|cash\s+sales|credit\s+card\s+(?:collections?|receipts?)|wholesale\s+receipts?|retail\s+receipts?|pos\s+receipts?|lockbox\s+receipts?|ecommerce\s+collections?|insurance\s+proceeds?|asset\s+sale\s+proceeds?|royalties|government\s+receipts?|medicare\s+receipts?|other\s+(?:operating\s+)?receipts?|tax\s+refunds?)\b/i.test(low)) {
    return { key: "RECEIPT_SUB", priority: 4, additive: true };
  }

  // Total Disbursements vs Disbursement Sub-Lines (RT115-14: section-aware so below-the-line CapEx/Interest/Restructuring after TOTAL_DISB never break op disb footing!)
  if (/\b(?:total\s+(?:operating\s+|cash\s+)?disbursements?|total\s+cash\s+outflows?)\b/i.test(low) || /^\s*(?:operating\s+)?(?:cash\s+)?disbursements?\s*(?:\([^)]*\))?$/i.test(low)) {
    return { key: "TOTAL_DISB", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (
    !ctx.seenTotalDisb &&
    /\b(?:payroll(?:\s*(?:&|and)\s*benefits?)?|wages|benefits|severance|bonus|vendor\s+(?:payments?|disbursements?)|critical\s+vendor|a\/?p\s+disbursements?|trade\s+payables?\s+payments?|suppliers?|merchandise|cogs|inventory\s+purchases?|freight|logistics|insurance|marketing|advertising|it\s*\/?\s*software|saas|rent(?:\s*(?:&|and)\s*(?:occupancy|utilities))?|utilities|facilities|cash\s+interest|interest\s+payments?|cash\s+taxes?|sales\s+tax|property\s+tax|tax\s+payments?|capex|capital\s+expenditures?|professional\s+fees|legal\s+fees|advisory\s+fees|restructuring\s+fees|dip\s+fees|other\s+(?:operating\s+)?disbursements?)\b/i.test(low) &&
    !/\b(?:past-?\s*due|overdue|stretched|overhang|accrued|payable\s+balance|proceeds)\b/i.test(low)
  ) {
    return { key: "DISB_SUB", priority: 4, additive: true };
  }

  // Net Operating Cash Flow
  if (/\b(?:net\s+operating\s+cash\s+flow|operating\s+cash\s+flow|net\s+cash\s+flow\s+before\s+financing)\b/i.test(low)) {
    return { key: "NET_OP_CF", priority: 5 };
  }

  // Debt Maturity & Additive Financing CF (RT115-07!)
  if (/\b(?:debt\s+maturit(?:y|ies)|principal\s+(?:repayment|amortization|maturity)|scheduled\s+debt\s+service|term\s+loan\s+amortization)\b/i.test(low)) {
    return { key: "DEBT_MATURITY", priority: 5 };
  }
  if (/\b(?:(?:total|net)\s+financing\s+cash\s+flows?|cash\s+flow\s+from\s+financing)\b/i.test(low)) {
    return { key: "FINANCING_CF", priority: 5 };
  }
  if (/\b(?:revolver\s+(?:draw|borrowing|repayment|paydown)(?:\s*\/?\s*\(?repay(?:ment)?\)?)?|net\s+revolver\s+(?:draw|activity)|dip\s+(?:facility\s+)?draw|term\s+loan\s+draw|equity\s+(?:injection|cure)|adequate\s+protection|other\s+financing)\b/i.test(low)) {
    return { key: "FINANCING_CF", priority: 4, additive: true };
  }

  // Revolver / ABL Facility & Total Liquidity (RT115-14: prioritize Ending, skip Beginning revolver balance!)
  if (/\b(?:revolver\s+commitment|total\s+revolver\s+(?:size|facility|commitment)|credit\s+facility\s+commitment|abl\s+commitment)\b/i.test(low)) {
    return { key: "REV_COMMIT", priority: 5 };
  }
  if (/\b(?:borrowing\s+base|abl\s+borrowing\s+base|eligible\s+borrowing\s+base)\b/i.test(low)) {
    return { key: "BORROWING_BASE", priority: 5 };
  }
  if (/\b(?:revolver\s+(?:drawn|balance|outstanding|borrowings?)|drawn\s+revolver|abl\s+(?:drawn|balance))\b/i.test(low) && !/\b(?:beg(?:inning)?|opening)\b/i.test(low)) {
    return { key: "REV_DRAWN", priority: /\b(?:end(?:ing)?|closing)\b/i.test(low) ? 6 : 5 };
  }
  if (/\b(?:letters?\s+of\s+credit|l\/?c\s+(?:usage|issued|outstanding|sublimit\s+used)|outstanding\s+l\/?cs?)\b/i.test(low)) {
    return { key: "LC_USAGE", priority: 5 };
  }
  if (/\b(?:(?:net\s+)?revolver\s+availability|undrawn\s+revolver(?:\s+availability)?|abl\s+availability|unused\s+revolver|excess\s+availability)\b/i.test(low) && !/\b(?:beg(?:inning)?|opening|min(?:imum)?)\b/i.test(low)) {
    return { key: "REV_AVAIL", priority: /\b(?:end(?:ing)?|closing)\b/i.test(low) ? 6 : 5 };
  }
  if (/\b(?:total\s+(?:available\s+)?liquidity|ending\s+total\s+liquidity|available\s+liquidity)\b/i.test(low)) {
    return { key: "TOTAL_LIQ", priority: 5 };
  }

  // Past-Due AP / Vendor Stretch Overhang (RT115-14: include full "accounts payable"!)
  if (/\b(?:past-?\s*due\s+(?:a\/?p|accounts\s+payable|payables?)|overdue\s+(?:a\/?p|accounts\s+payable|payables?|vendors?)|a\/?p\s+(?:overhang|stretch)|stretched\s+(?:a\/?p|accounts\s+payable|payables?)|vendor\s+arrears)\b/i.test(low)) {
    return { key: "PAST_DUE_AP", priority: 5 };
  }

  return null;
}

function parseLiquidityWorkbook(wb: XlsxWorkbookModel, overrideCcy?: string): ParsedLiquidityTable | null {
  interface SheetCandidate {
    sheetName: string;
    grid: Map<number, Map<number, { raw: string; num?: number; isDateFmt: boolean; addr: string; err: boolean }>>;
    maxRow: number;
    maxCol: number;
    periodRow: number;
    periodCols: Array<{ col: number; period: string; cadence: "WEEKLY" | "MONTHLY"; seqStep: number; isEpochDay: boolean }>;
    banner: string;
    explicitScale?: number;
    sheetCcy?: string;
    isEu: boolean;
  }

  const candidates: SheetCandidate[] = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<number, Map<number, { raw: string; num?: number; isDateFmt: boolean; addr: string; err: boolean }>>();
    let maxRow = 0;
    let maxCol = 0;
    let euHits = 0;
    let euIntGroupHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      const rv = cell.evaluatedValue ?? cell.cachedValue;
      const raw = rv === null || rv === undefined ? "" : String(rv);
      if (raw && !cell.isDateFmt) {
        const tr = raw.trim().replace(/^[($€£¥₹+-]+|[)]+$/g, "").trim();
        if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(tr)) euHits++;
        else if (/^\d{1,3}(?:\.\d{3}){2,}$/.test(tr)) euHits += 2;
        else if (/^\d{1,3}\.\d{3}$/.test(tr)) euIntGroupHits++;
        else if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(tr) || /^\d{1,3}(?:,\d{3})+$/.test(tr)) usHits++;
      }
      const err = isErrorToken(raw) || cell.staleCheckStatus === "EVAL_ERROR";
      if (!grid.has(cell.row)) grid.set(cell.row, new Map());
      grid.get(cell.row)!.set(cell.col, {
        raw,
        num: typeof rv === "number" && Number.isFinite(rv) ? rv : undefined,
        isDateFmt: Boolean(cell.isDateFmt),
        addr,
        err,
      });
    }

    const preliminaryEu = euHits > usHits && euHits >= 2;
    let periodRow = -1;
    let periodCols: SheetCandidate["periodCols"] = [];
    for (let r = 1; r <= Math.min(maxRow, 30); r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const found: SheetCandidate["periodCols"] = [];
      for (let c = 1; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell) continue;
        const p = detectLiquidityPeriod(cell.raw, found.length, {
          isDateFmt: cell.isDateFmt,
          numVal: cell.num,
          euLocale: preliminaryEu,
        });
        if (p) found.push({ col: c, period: p.label, cadence: p.cadence, seqStep: p.seqStep, isEpochDay: p.isEpochDay });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        periodRow = r;
      }
    }
    if (periodCols.length < 2) continue;

    const weeklyCount = periodCols.filter((x) => x.cadence === "WEEKLY").length;
    const sheetCadence: "WEEKLY" | "MONTHLY" = weeklyCount >= periodCols.length / 2 ? "WEEKLY" : "MONTHLY";
    const seenP = new Set<string>();
    periodCols = periodCols.filter((pc) => {
      if (pc.cadence !== sheetCadence || seenP.has(pc.period)) return false;
      seenP.add(pc.period);
      return true;
    });
    if (periodCols.length < 2) continue;

    const preLines: string[] = [];
    for (let r = 1; r < periodRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const ln = [...rm.values()].map((x) => x.raw).filter(Boolean).join(" ");
      if (ln) preLines.push(ln);
    }
    const banner = `${sheet.name.replace(/[_-]+/g, " ")} ${preLines.join(" ")}`;
    const explicitScale = detectScale(banner);
    const sheetCcy = detectCurrency(banner);
    const isEu =
      preliminaryEu ||
      (usHits === 0 && euIntGroupHits >= 3 && (sheetCcy === "EUR" || sheetCcy === "CHF"));

    candidates.push({ sheetName: sheet.name, grid, maxRow, maxCol, periodRow, periodCols, banner, explicitScale, sheetCcy, isEu });
  }

  if (candidates.length === 0) return null;

  // RT115-13: Derive primaryScale, autoDetectedCcy & seenCurrencies STRICTLY from actual liquidity sheets!
  let primaryScale = 1;
  let autoDetectedCcy: string | undefined;
  const seenCurrencies = new Set<string>();
  const parseWarnings: string[] = [];

  for (const cand of candidates) {
    if (primaryScale === 1 && cand.explicitScale && cand.explicitScale !== 1) primaryScale = cand.explicitScale;
    if (cand.sheetCcy) {
      seenCurrencies.add(cand.sheetCcy);
      if (!autoDetectedCcy) autoDetectedCcy = cand.sheetCcy;
    }
  }
  let detectedCcy = overrideCcy?.toUpperCase() || autoDetectedCcy;
  if (overrideCcy && autoDetectedCcy && overrideCcy.toUpperCase() !== autoDetectedCcy) {
    parseWarnings.push(`Currency label overridden from ${autoDetectedCcy} to ${overrideCcy.toUpperCase()} without FX conversion.`);
  }

  const periodMap = new Map<string, ParsedLiquidityTable["periods"][number]>();
  const primarySheet = candidates[0]!.sheetName;

  for (const cand of candidates) {
    const sheetScale = cand.explicitScale ?? primaryScale;
    if (cand.explicitScale === undefined && primaryScale !== 1) {
      parseWarnings.push(`Sheet "${cand.sheetName}" has no explicit scale banner; inherited liquidity schedule scale.`);
    }
    const firstPeriodCol = Math.min(...cand.periodCols.map((p) => p.col));
    let seenTotalDisb = false;

    for (let r = cand.periodRow + 1; r <= cand.maxRow; r++) {
      const rm = cand.grid.get(r);
      if (!rm) continue;
      const parts: string[] = [];
      for (let c = 1; c < firstPeriodCol; c++) {
        const cell = rm.get(c);
        if (cell?.raw?.trim()) parts.push(cell.raw.trim());
      }
      const label = parts.join(" ").trim();
      if (!label) continue;
      const cls = classifyLiquidityRow(label, { seenTotalDisb });
      if (!cls) continue;
      if (cls.key === "TOTAL_DISB") seenTotalDisb = true;
      const rowScale = detectScale(label) ?? sheetScale;

      for (const pc of cand.periodCols) {
        const cell = rm.get(pc.col);
        if (!cell) continue;
        const ref: LiquidityAuditRef = { sheet: cand.sheetName, address: cell.addr, label };
        if (!periodMap.has(pc.period)) {
          periodMap.set(pc.period, {
            period: pc.period,
            cadence: pc.cadence,
            seqStep: pc.seqStep,
            isEpochDay: pc.isEpochDay,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(pc.period)!;
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val = cell.num;
        let hasInlineMult = false;
        let ccy: string | undefined;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, cand.isEu);
          if (parsed) {
            val = parsed.value;
            hasInlineMult = parsed.hasInlineMult;
            ccy = parsed.ccy;
          }
        }
        if (ccy) {
          seenCurrencies.add(ccy);
          if (!detectedCcy) detectedCcy = ccy;
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        const scaledVal = hasInlineMult ? val : val * rowScale;
        const nextEntry: LiqRawEntry = {
          value: scaledVal,
          rawSign: scaledVal < 0 ? -1 : scaledVal > 0 ? 1 : 0,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive && existing.ref.sheet === nextEntry.ref.sheet) {
          existing.value += nextEntry.value;
          existing.sourceRefs = [...existing.sourceRefs, ref];
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter(
    (p) =>
      p.fields.has("BEG_CASH") ||
      p.fields.has("END_CASH") ||
      p.fields.has("TOTAL_LIQ") ||
      (p.fields.has("TOTAL_RECEIPTS") && p.fields.has("TOTAL_DISB")),
  );
  if (periods.length < 2) return null;

  const weeklyCnt = periods.filter((p) => p.cadence === "WEEKLY").length;
  const cadence: "WEEKLY" | "MONTHLY" = weeklyCnt >= periods.length / 2 ? "WEEKLY" : "MONTHLY";
  const filteredPeriods = periods.filter((p) => p.cadence === cadence);
  if (filteredPeriods.length < 2) return null;

  const mixedCurrencies = !overrideCcy && seenCurrencies.size > 1 ? [...seenCurrencies].sort() : undefined;
  return {
    sheetName: primarySheet,
    currency: (detectedCcy || "USD").toUpperCase(),
    cadence,
    moneyScale: primaryScale,
    parseWarnings,
    mixedCurrencies,
    periods: filteredPeriods,
  };
}

function parseLiquidityPdf(pdfDoc: PdfExtractionResult, overrideCcy?: string): ParsedLiquidityTable | null {
  const periodMap = new Map<string, ParsedLiquidityTable["periods"][number]>();
  const allBanner = pdfDoc.tables.map((t) => `${t.title ?? ""} ${t.bannerText ?? ""}`).join(" ");
  const autoCcy = detectCurrency(allBanner);
  const currency = (overrideCcy || autoCcy || "USD").toUpperCase();
  const baseScale = detectScale(allBanner) ?? 1;
  const parseWarnings: string[] = [];
  const seenCurrencies = new Set<string>();
  if (autoCcy) seenCurrencies.add(autoCcy);
  if (overrideCcy && autoCcy && overrideCcy.toUpperCase() !== autoCcy) {
    parseWarnings.push(`Currency label overridden from ${autoCcy} to ${overrideCcy.toUpperCase()} without FX conversion.`);
  }

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const tblScale = detectScale(tblBanner) ?? baseScale;
    const tblCcy = detectCurrency(tblBanner);
    if (tblCcy) seenCurrencies.add(tblCcy);
    const cols: Array<{ idx: number; p: NonNullable<ReturnType<typeof detectLiquidityPeriod>> }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectLiquidityPeriod(tbl.headers[hi]!, cols.length, { euLocale: pdfDoc.detectedLocale === "EU" });
      if (p) cols.push({ idx: hi, p });
    }
    if (cols.length < 2) continue;
    // RT115-21: Derive headerOffset dynamically from actual non-period leading columns vs row cell width!
    const sampleCellLen = tbl.rows.find((r) => r.cells.length > 0)?.cells.length ?? 0;
    const headerOffset =
      sampleCellLen > 0 && tbl.headers.length > sampleCellLen
        ? tbl.headers.length - sampleCellLen
        : tbl.headers.length > 0 && !detectLiquidityPeriod(tbl.headers[0]!, 0, { euLocale: pdfDoc.detectedLocale === "EU" })
          ? 1
          : 0;

    let seenTotalDisb = false;
    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyLiquidityRow(row.label, { seenTotalDisb });
      if (!cls) continue;
      if (cls.key === "TOTAL_DISB") seenTotalDisb = true;
      const rowScale = detectScale(row.label) ?? tblScale;
      for (const { idx, p } of cols) {
        const ci = idx - headerOffset;
        if (ci < 0 || ci >= row.cells.length) continue;
        const cell = row.cells[ci]!;
        const ref: LiquidityAuditRef = { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${ri + 1}C${ci + 1}`, label: row.label };
        if (!periodMap.has(p.label)) {
          periodMap.set(p.label, {
            period: p.label,
            cadence: p.cadence,
            seqStep: p.seqStep,
            isEpochDay: p.isEpochDay,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(p.label)!;
        if (isErrorToken(cell.rawText)) {
          pb.formulaErrors.push({ label: row.label, raw: cell.rawText, ref });
          continue;
        }
        const parsed = parseNumericToken(cell.rawText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        if (parsed.ccy) seenCurrencies.add(parsed.ccy);
        const scaledVal = parsed.hasInlineMult ? parsed.value : parsed.value * rowScale;
        const nextEntry: LiqRawEntry = {
          value: scaledVal,
          rawSign: scaledVal < 0 ? -1 : scaledVal > 0 ? 1 : 0,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive && existing.ref.sheet === nextEntry.ref.sheet) {
          existing.value += nextEntry.value;
          existing.sourceRefs = [...existing.sourceRefs, ref];
        }
      }
    }
  }

  // RT115-21: Mirror workbook filter (accept Receipts + Disbursements schedules even without Beg/End Cash!)
  const periods = [...periodMap.values()].filter(
    (p) =>
      p.fields.has("BEG_CASH") ||
      p.fields.has("END_CASH") ||
      p.fields.has("TOTAL_LIQ") ||
      (p.fields.has("TOTAL_RECEIPTS") && p.fields.has("TOTAL_DISB")),
  );
  if (periods.length < 2) return null;
  const weeklyCnt = periods.filter((p) => p.cadence === "WEEKLY").length;
  const cadence: "WEEKLY" | "MONTHLY" = weeklyCnt >= periods.length / 2 ? "WEEKLY" : "MONTHLY";
  const filteredPeriods = periods.filter((p) => p.cadence === cadence);
  if (filteredPeriods.length < 2) return null;

  const mixedCurrencies = !overrideCcy && seenCurrencies.size > 1 ? [...seenCurrencies].sort() : undefined;
  return {
    sheetName: pdfDoc.fileName || "PDF Schedule",
    currency,
    cadence,
    moneyScale: baseScale,
    parseWarnings,
    mixedCurrencies,
    periods: filteredPeriods,
  };
}

function scoreToLiquidityGrade(score: number): LiquidityAuditMetrics["liquidityGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runLiquidityRunwayAudit(
  input: LiquidityAuditInput,
  options: LiquidityAuditOptions = {},
): LiquidityRunwayReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "13w_cashflow.xlsx";
  const evaluatedAtIso = new Date().toISOString();

  const xlsxTbl = input.xlsxModel ? parseLiquidityWorkbook(input.xlsxModel, options.currency) : null;
  const tbl = xlsxTbl ?? (input.pdfDoc ? parseLiquidityPdf(input.pdfDoc, options.currency) : null);

  if (!tbl) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        cadence: "WEEKLY",
        currency: (options.currency || "USD").toUpperCase(),
        isCashGenerative: false,
        covenantBreachCount: 0,
        goingConcernRisk: "N/A",
        liquidityScore: 0,
        liquidityGrade: "N/A",
      },
      schedule: [],
      checks: [],
      warnings: ["No 13-Week Direct Cash Flow (W1..W13 / WE dates) or Monthly Liquidity Runway schedule detected."],
    };
  }

  const ccy = tbl.currency;
  const cadence = tbl.cadence;
  const unitLabel = cadence === "WEEKLY" ? "weeks" : "months";
  const sorted = [...tbl.periods].sort((a, b) => a.seqStep - b.seqStep);
  const checks: LiquidityAuditCheck[] = [];
  const warnings: string[] = [...tbl.parseWarnings];
  const schedule: LiquidityPeriodSnapshot[] = [];
  let seq = 1;

  const pushCheck = (c: Omit<LiquidityAuditCheck, "id" | "currency">) => {
    checks.push({ id: `LIQ-${seq++}`, currency: ccy, ...c });
  };

  if (tbl.mixedCurrencies && tbl.mixedCurrencies.length > 1) {
    warnings.push(`Multiple currencies detected across liquidity tabs (${tbl.mixedCurrencies.join(", ")}) without FX translation.`);
    pushCheck({
      kind: "LIQ_EVAL_ERROR",
      status: "WARNING",
      severity: "MEDIUM",
      sheetName: tbl.sheetName,
      period: "Workbook",
      title: `Mixed Reporting Currencies Detected (${tbl.mixedCurrencies.join(" / ")})`,
      detail: `Liquidity workbook contains mixed currencies (${tbl.mixedCurrencies.join(", ")}); ensure cash & revolver lines share one currency.`,
      refs: [],
    });
  }

  const defaultTol = Math.max(100, tbl.moneyScale * 0.005);
  const tol = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0 ? options.materiality : defaultTol;

  // RT115-18: Validate options.minCashCovenant & options.minLiquidityCovenant (reject NaN/negative) + warn on sheet override!
  const optMinCash =
    options.minCashCovenant !== undefined && Number.isFinite(options.minCashCovenant) && options.minCashCovenant >= 0
      ? options.minCashCovenant
      : undefined;
  const optMinLiq =
    options.minLiquidityCovenant !== undefined && Number.isFinite(options.minLiquidityCovenant) && options.minLiquidityCovenant >= 0
      ? options.minLiquidityCovenant
      : undefined;
  if (options.minCashCovenant !== undefined && optMinCash === undefined) {
    warnings.push(`Ignored invalid minCashCovenant option (${String(options.minCashCovenant)}).`);
  }
  if (options.minLiquidityCovenant !== undefined && optMinLiq === undefined) {
    warnings.push(`Ignored invalid minLiquidityCovenant option (${String(options.minLiquidityCovenant)}).`);
  }
  if (optMinCash !== undefined && sorted.some((p) => p.fields.has("MIN_CASH_COV"))) {
    warnings.push(`CLI/Option minCashCovenant (${formatLiquidityMoney(optMinCash, ccy)}) overrode sheet Minimum Cash Covenant row.`);
  }
  if (optMinLiq !== undefined && sorted.some((p) => p.fields.has("MIN_LIQ_COV"))) {
    warnings.push(`CLI/Option minLiquidityCovenant (${formatLiquidityMoney(optMinLiq, ccy)}) overrode sheet Minimum Liquidity Covenant row.`);
  }

  // RT115-06: Infer table-level sign convention for TOTAL_DISB & DISB_SUB (instead of per-cell Math.abs!)
  const inferSignMultiplier = (key: LiqFieldKey): number => {
    let negCnt = 0;
    let posCnt = 0;
    for (const p of sorted) {
      const v = p.fields.get(key)?.value;
      if (v === undefined) continue;
      if (v < 0) negCnt++;
      else if (v > 0) posCnt++;
    }
    return negCnt > posCnt ? -1 : 1; // multiply by -1 if outflows are entered negative so positive = outflow!
  };
  const totalDisbSignMult = inferSignMultiplier("TOTAL_DISB");
  const disbSubSignMult = inferSignMultiplier("DISB_SUB");
  const hasBothDisb = sorted.some((p) => p.fields.has("TOTAL_DISB") && p.fields.has("DISB_SUB"));
  if (hasBothDisb && totalDisbSignMult !== disbSubSignMult) {
    warnings.push("Sign convention mismatch between Total Disbursements and Disbursement Sub-Lines (one entered positive, the other negative).");
  }

  const refsByPeriod = new Map<string, Map<LiqFieldKey, LiquidityAuditRef[]>>();

  let minEndingCash: number | undefined;
  let minEndingCashPeriod: string | undefined;
  let minTotalLiquidity: number | undefined;
  let minTotalLiquidityPeriod: string | undefined;
  let zeroCashPeriod: string | undefined;
  let zeroLiquidityPeriod: string | undefined;
  let covenantBreachCount = 0;

  let cumShock15 = 0;
  let cumShock25 = 0;
  let downside15MinLiquidity: number | undefined;
  let downside15MinFloor = 0;
  let downside15BreachPeriod: string | undefined;
  let severe25MinLiquidity: number | undefined;
  let severe25MinFloor = 0;
  let severe25BreachPeriod: string | undefined;
  let totalReceiptsSum = 0;

  let opBurnSum = 0;
  let opBurnPeriods = 0;
  let finSupportSum = 0;

  for (let i = 0; i < sorted.length; i++) {
    const pb = sorted[i]!;
    const f = pb.fields;
    const refsMap = new Map<LiqFieldKey, LiquidityAuditRef[]>();
    for (const [k, e] of f.entries()) refsMap.set(k, e.sourceRefs);
    refsByPeriod.set(pb.period, refsMap);
    const refsOf = (...keys: LiqFieldKey[]): LiquidityAuditRef[] => keys.flatMap((k) => refsMap.get(k) ?? []);
    const get = (k: LiqFieldKey): number | undefined => f.get(k)?.value;

    for (const fe of pb.formulaErrors) {
      pushCheck({
        kind: "LIQ_EVAL_ERROR",
        status: "FAIL",
        severity: "CRITICAL",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Formula Error in ${fe.label} (${pb.period})`,
        detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluates to ${fe.raw}.`,
        refs: [fe.ref],
      });
    }

    const beginningCash = get("BEG_CASH");
    const totalReceipts = get("TOTAL_RECEIPTS");
    const receiptSubLinesSum = get("RECEIPT_SUB");
    const totalDisbRaw = get("TOTAL_DISB");
    const disbSubRaw = get("DISB_SUB");
    const totalDisbursements = totalDisbRaw !== undefined ? totalDisbRaw * totalDisbSignMult : undefined;
    const disbursementSubLinesSum = disbSubRaw !== undefined ? disbSubRaw * disbSubSignMult : undefined;
    const reportedNetOpCf = get("NET_OP_CF");
    const computedNetOpCf = totalReceipts !== undefined && totalDisbursements !== undefined ? totalReceipts - totalDisbursements : undefined;
    const netOperatingCashFlow = reportedNetOpCf ?? computedNetOpCf;
    const financingCashFlow = get("FINANCING_CF");
    const debtServiceMaturity = get("DEBT_MATURITY") !== undefined ? Math.abs(get("DEBT_MATURITY")!) : undefined;
    const endingCash = get("END_CASH");

    const revolverCommitment = get("REV_COMMIT");
    const borrowingBase = get("BORROWING_BASE");
    const revolverDrawn = get("REV_DRAWN") !== undefined ? Math.abs(get("REV_DRAWN")!) : undefined;
    const lettersOfCredit = get("LC_USAGE") !== undefined ? Math.abs(get("LC_USAGE")!) : undefined;
    const availabilityBlock = get("AVAIL_BLOCK") !== undefined ? Math.abs(get("AVAIL_BLOCK")!) : undefined;
    const revolverAvailability = get("REV_AVAIL");
    const totalLiquidity = get("TOTAL_LIQ");
    const minCashCov = optMinCash ?? get("MIN_CASH_COV");
    const minLiqCov = optMinLiq ?? get("MIN_LIQ_COV");
    const pastDueAp = get("PAST_DUE_AP") !== undefined ? Math.abs(get("PAST_DUE_AP")!) : undefined;

    // 1. Operating Receipts Sub-Lines Footing
    if (totalReceipts !== undefined && receiptSubLinesSum !== undefined) {
      const diff = totalReceipts - receiptSubLinesSum;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "LIQ_RECEIPTS_FOOT",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Operating Receipts Footing (${pb.period})`,
        detail: `Reported Total Receipts (${formatLiquidityMoney(totalReceipts, ccy)}) vs Sum of Receipt Lines (${formatLiquidityMoney(receiptSubLinesSum, ccy)}); variance ${formatLiquidityMoney(diff, ccy)}.`,
        expectedValue: receiptSubLinesSum,
        actualValue: totalReceipts,
        variance: diff,
        unit: "MONEY",
        refs: refsOf("TOTAL_RECEIPTS", "RECEIPT_SUB"),
      });
    }

    // 2. Operating Disbursements Sub-Lines Footing (RT115-06: sign-convention aware!)
    if (totalDisbursements !== undefined && disbursementSubLinesSum !== undefined) {
      const diff = totalDisbursements - disbursementSubLinesSum;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "LIQ_DISBURSEMENTS_FOOT",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Operating Disbursements Footing (${pb.period})`,
        detail: `Reported Total Disbursements (${formatLiquidityMoney(totalDisbursements, ccy)}) vs Sum of Disbursement Lines (${formatLiquidityMoney(disbursementSubLinesSum, ccy)}); variance ${formatLiquidityMoney(diff, ccy)}.`,
        expectedValue: disbursementSubLinesSum,
        actualValue: totalDisbursements,
        variance: diff,
        unit: "MONEY",
        refs: refsOf("TOTAL_DISB", "DISB_SUB"),
      });
    }

    // RT115-03: Reconcile reported Net Operating Cash Flow against Total Receipts - Total Disbursements!
    if (reportedNetOpCf !== undefined && computedNetOpCf !== undefined) {
      const diff = reportedNetOpCf - computedNetOpCf;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "LIQ_CASH_ROLLFORWARD",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "CRITICAL",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Net Operating Cash Flow Reconciliation (${pb.period})`,
        detail: `Total Receipts (${formatLiquidityMoney(totalReceipts!, ccy)}) − Total Disbursements (${formatLiquidityMoney(totalDisbursements!, ccy)}) = ${formatLiquidityMoney(computedNetOpCf, ccy)} vs Reported Net Operating CF ${formatLiquidityMoney(reportedNetOpCf, ccy)} (var ${formatLiquidityMoney(diff, ccy)}).`,
        expectedValue: computedNetOpCf,
        actualValue: reportedNetOpCf,
        variance: diff,
        unit: "MONEY",
        refs: refsOf("TOTAL_RECEIPTS", "TOTAL_DISB", "NET_OP_CF"),
      });
    }

    // 3. Direct Cash Flow Bridge (RT115-15: deterministic debt maturity handling + DEBT_MATURITY ref!)
    let impliedEndingCash: number | undefined;
    if (beginningCash !== undefined && endingCash !== undefined && netOperatingCashFlow !== undefined) {
      const fin = financingCashFlow ?? 0;
      const candWithoutMat = beginningCash + netOperatingCashFlow + fin;
      const candWithMat = debtServiceMaturity !== undefined ? candWithoutMat - debtServiceMaturity : candWithoutMat;
      const usedDebtMat =
        debtServiceMaturity !== undefined &&
        debtServiceMaturity > tol &&
        (financingCashFlow === undefined || Math.abs(endingCash - candWithMat) < Math.abs(endingCash - candWithoutMat));
      impliedEndingCash = usedDebtMat ? candWithMat : candWithoutMat;
      const diff = endingCash - impliedEndingCash;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "LIQ_CASH_ROLLFORWARD",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "CRITICAL",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Direct Cash Rollforward Bridge (${pb.period})`,
        detail: `Beg Cash (${formatLiquidityMoney(beginningCash, ccy)}) + Net Op CF (${formatLiquidityMoney(netOperatingCashFlow, ccy)})${fin !== 0 ? ` + Financing (${formatLiquidityMoney(fin, ccy)})` : ""}${usedDebtMat ? ` − Debt Maturity (${formatLiquidityMoney(debtServiceMaturity!, ccy)})` : ""} = ${formatLiquidityMoney(impliedEndingCash, ccy)} vs Reported Ending Cash ${formatLiquidityMoney(endingCash, ccy)} (var ${formatLiquidityMoney(diff, ccy)}).`,
        expectedValue: impliedEndingCash,
        actualValue: endingCash,
        variance: diff,
        unit: "MONEY",
        refs: refsOf("BEG_CASH", "TOTAL_RECEIPTS", "TOTAL_DISB", "NET_OP_CF", "FINANCING_CF", "DEBT_MATURITY", "END_CASH"),
      });
    }

    // 4. Carryforward Continuity (RT115-08: ONLY check consecutive periods; emit warning on gaps!)
    if (i > 0) {
      const prevSnap = schedule[i - 1]!;
      const stepDiff = pb.seqStep - prevSnap.seqStep;
      const isConsecutive = pb.isEpochDay && prevSnap.isEpochDay ? stepDiff >= 5 && stepDiff <= 10 : stepDiff === 1;
      if (!isConsecutive) {
        warnings.push(`Non-consecutive period gap detected between ${prevSnap.period} and ${pb.period}; skipped direct carryforward check across gap.`);
      } else if (beginningCash !== undefined && prevSnap.endingCash !== undefined) {
        const diff = beginningCash - prevSnap.endingCash;
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "LIQ_CASH_ROLLFORWARD",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "CRITICAL",
          sheetName: tbl.sheetName,
          period: `${prevSnap.period} → ${pb.period}`,
          title: `Cash Carryforward Continuity (${prevSnap.period} → ${pb.period})`,
          detail: `${pb.period} Beginning Cash (${formatLiquidityMoney(beginningCash, ccy)}) vs ${prevSnap.period} Ending Cash (${formatLiquidityMoney(prevSnap.endingCash, ccy)}); variance ${formatLiquidityMoney(diff, ccy)}.`,
          expectedValue: prevSnap.endingCash,
          actualValue: beginningCash,
          variance: diff,
          unit: "MONEY",
          refs: [...(refsByPeriod.get(prevSnap.period)?.get("END_CASH") ?? []), ...refsOf("BEG_CASH")],
        });
      }
    }

    // 5. Revolver / ABL Availability & Overadvance Detection (RT115-05 & RT115-14!)
    let ablDeficiency = 0;
    if (revolverCommitment !== undefined || borrowingBase !== undefined) {
      const cap =
        revolverCommitment !== undefined && borrowingBase !== undefined
          ? Math.min(revolverCommitment, borrowingBase)
          : (borrowingBase ?? revolverCommitment)!;
      const rawAvail = cap - (revolverDrawn ?? 0) - (lettersOfCredit ?? 0) - (availabilityBlock ?? 0);
      if (rawAvail < -tol) {
        ablDeficiency = -rawAvail;
        pushCheck({
          kind: "LIQ_REVOLVER_AVAILABILITY",
          status: "FAIL",
          severity: "CRITICAL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `ABL Overadvance / Borrowing Base Deficiency (${pb.period})`,
          detail: `Drawn (${formatLiquidityMoney(revolverDrawn ?? 0, ccy)}) + LCs (${formatLiquidityMoney(lettersOfCredit ?? 0, ccy)})${availabilityBlock ? ` + Block (${formatLiquidityMoney(availabilityBlock, ccy)})` : ""} exceeds Effective Cap (${formatLiquidityMoney(cap, ccy)}) by ${formatLiquidityMoney(ablDeficiency, ccy)} — mandatory prepayment / Event of Default!`,
          expectedValue: cap,
          actualValue: (revolverDrawn ?? 0) + (lettersOfCredit ?? 0) + (availabilityBlock ?? 0),
          variance: rawAvail,
          unit: "MONEY",
          refs: refsOf("REV_COMMIT", "BORROWING_BASE", "REV_DRAWN", "LC_USAGE", "AVAIL_BLOCK", "REV_AVAIL"),
        });
      }
      if (revolverAvailability !== undefined) {
        const expectedAvail = Math.max(0, rawAvail);
        const diff = revolverAvailability - expectedAvail;
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "LIQ_REVOLVER_AVAILABILITY",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "HIGH",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Revolver / ABL Availability Proof (${pb.period})`,
          detail: `Effective Cap (${formatLiquidityMoney(cap, ccy)}) − Drawn (${formatLiquidityMoney(revolverDrawn ?? 0, ccy)}) − LCs (${formatLiquidityMoney(lettersOfCredit ?? 0, ccy)})${availabilityBlock ? ` − Block (${formatLiquidityMoney(availabilityBlock, ccy)})` : ""} = ${formatLiquidityMoney(expectedAvail, ccy)} vs Reported Availability ${formatLiquidityMoney(revolverAvailability, ccy)}.`,
          expectedValue: expectedAvail,
          actualValue: revolverAvailability,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("REV_COMMIT", "BORROWING_BASE", "REV_DRAWN", "LC_USAGE", "AVAIL_BLOCK", "REV_AVAIL"),
        });
      }
    }

    const effectiveTotalLiq =
      totalLiquidity !== undefined
        ? totalLiquidity - ablDeficiency
        : endingCash !== undefined && revolverAvailability !== undefined
          ? endingCash + revolverAvailability - ablDeficiency
          : endingCash !== undefined
            ? endingCash - ablDeficiency
            : undefined;

    if (totalLiquidity !== undefined && endingCash !== undefined && revolverAvailability !== undefined) {
      const expectedLiq = endingCash + revolverAvailability;
      const diff = totalLiquidity - expectedLiq;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "LIQ_REVOLVER_AVAILABILITY",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Total Liquidity Footing (${pb.period})`,
        detail: `Ending Cash (${formatLiquidityMoney(endingCash, ccy)}) + Revolver Availability (${formatLiquidityMoney(revolverAvailability, ccy)}) = ${formatLiquidityMoney(expectedLiq, ccy)} vs Reported Total Liquidity ${formatLiquidityMoney(totalLiquidity, ccy)}.`,
        expectedValue: expectedLiq,
        actualValue: totalLiquidity,
        variance: diff,
        unit: "MONEY",
        refs: refsOf("END_CASH", "REV_AVAIL", "TOTAL_LIQ"),
      });
    }

    // 6. Minimum Cash & Minimum Liquidity Covenants (RT115-18: clean 0-floor formatting!)
    if (minCashCov !== undefined && endingCash !== undefined) {
      const cushion = endingCash - minCashCov;
      const cushionPctStr = minCashCov > 0 ? `${((cushion / minCashCov) * 100).toFixed(1)}%` : cushion < -tol ? "Breach" : "N/A";
      const status: LiquidityAuditCheck["status"] =
        cushion < -tol ? "FAIL" : minCashCov > 0 && (cushion / minCashCov) * 100 < 15 ? "WARNING" : "PASS";
      if (status === "FAIL") covenantBreachCount++;
      pushCheck({
        kind: "LIQ_MIN_CASH_COVENANT",
        status,
        severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Minimum Cash Covenant Test (${pb.period})`,
        detail: `Ending Cash (${formatLiquidityMoney(endingCash, ccy)}) vs Minimum Cash Covenant (${formatLiquidityMoney(minCashCov, ccy)}); cushion ${formatLiquidityMoney(cushion, ccy)} (${cushionPctStr}).`,
        expectedValue: minCashCov,
        actualValue: endingCash,
        variance: cushion,
        unit: "MONEY",
        refs: refsOf("END_CASH", "MIN_CASH_COV"),
      });
    }

    if (minLiqCov !== undefined && effectiveTotalLiq !== undefined) {
      const cushion = effectiveTotalLiq - minLiqCov;
      const cushionPctStr = minLiqCov > 0 ? `${((cushion / minLiqCov) * 100).toFixed(1)}%` : cushion < -tol ? "Breach" : "N/A";
      const status: LiquidityAuditCheck["status"] =
        cushion < -tol ? "FAIL" : minLiqCov > 0 && (cushion / minLiqCov) * 100 < 15 ? "WARNING" : "PASS";
      if (status === "FAIL") covenantBreachCount++;
      pushCheck({
        kind: "LIQ_MIN_CASH_COVENANT",
        status,
        severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
        sheetName: tbl.sheetName,
        period: pb.period,
        title: `Minimum Liquidity Covenant Test (${pb.period})`,
        detail: `Total Liquidity (${formatLiquidityMoney(effectiveTotalLiq, ccy)}) vs Minimum Liquidity Covenant (${formatLiquidityMoney(minLiqCov, ccy)}); cushion ${formatLiquidityMoney(cushion, ccy)} (${cushionPctStr}).`,
        expectedValue: minLiqCov,
        actualValue: effectiveTotalLiq,
        variance: cushion,
        unit: "MONEY",
        refs: refsOf("TOTAL_LIQ", "END_CASH", "REV_AVAIL", "MIN_LIQ_COV"),
      });
    }

    // 7. Track Troughs, Operating Burn, Downside Receipts Stress (-15% & -25%) vs Per-Period Covenant Floor (RT115-16!)
    if (endingCash !== undefined) {
      if (minEndingCash === undefined || endingCash < minEndingCash) {
        minEndingCash = endingCash;
        minEndingCashPeriod = pb.period;
      }
      if (endingCash < 0 && !zeroCashPeriod) zeroCashPeriod = pb.period;
    }
    if (effectiveTotalLiq !== undefined) {
      if (minTotalLiquidity === undefined || effectiveTotalLiq < minTotalLiquidity) {
        minTotalLiquidity = effectiveTotalLiq;
        minTotalLiquidityPeriod = pb.period;
      }
      if (effectiveTotalLiq < 0 && !zeroLiquidityPeriod) zeroLiquidityPeriod = pb.period;
    }
    if (totalReceipts !== undefined && totalReceipts > 0) {
      totalReceiptsSum += totalReceipts;
      cumShock15 += totalReceipts * 0.15;
      cumShock25 += totalReceipts * 0.25;
    }
    if (netOperatingCashFlow !== undefined) {
      opBurnSum += -netOperatingCashFlow;
      opBurnPeriods++;
    }
    if (financingCashFlow !== undefined) finSupportSum += financingCashFlow;

    let stressDownside15Liquidity: number | undefined;
    let stressSevere25Liquidity: number | undefined;
    if (effectiveTotalLiq !== undefined && totalReceiptsSum > 0) {
      stressDownside15Liquidity = effectiveTotalLiq - cumShock15;
      stressSevere25Liquidity = effectiveTotalLiq - cumShock25;
      const periodFloor = minLiqCov ?? minCashCov ?? 0;
      if (downside15MinLiquidity === undefined || stressDownside15Liquidity - periodFloor < downside15MinLiquidity - downside15MinFloor) {
        downside15MinLiquidity = stressDownside15Liquidity;
        downside15MinFloor = periodFloor;
      }
      if (stressDownside15Liquidity < periodFloor && !downside15BreachPeriod) downside15BreachPeriod = pb.period;
      if (severe25MinLiquidity === undefined || stressSevere25Liquidity - periodFloor < severe25MinLiquidity - severe25MinFloor) {
        severe25MinLiquidity = stressSevere25Liquidity;
        severe25MinFloor = periodFloor;
      }
      if (stressSevere25Liquidity < periodFloor && !severe25BreachPeriod) severe25BreachPeriod = pb.period;
    }

    // 8. Vendor Stretch / Past-Due AP Overhang (RT115-19: 0 pastDueAp -> PASS; no 999% sentinel!) & Material Debt Maturity Wall
    if (pastDueAp !== undefined && effectiveTotalLiq !== undefined) {
      if (pastDueAp <= tol) {
        pushCheck({
          kind: "LIQ_AP_OVERHANG_STRETCH",
          status: "PASS",
          severity: "INFO",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Vendor Stretch / Past-Due AP Overhang (${pb.period})`,
          detail: `No material past-due AP overhang (${formatLiquidityMoney(pastDueAp, ccy)}).`,
          expectedValue: 25.0,
          actualValue: 0,
          variance: -25.0,
          unit: "PCT",
          refs: refsOf("PAST_DUE_AP", "TOTAL_LIQ", "END_CASH"),
        });
      } else if (effectiveTotalLiq <= 0) {
        pushCheck({
          kind: "LIQ_AP_OVERHANG_STRETCH",
          status: "FAIL",
          severity: "HIGH",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Vendor Stretch / Past-Due AP Overhang (${pb.period})`,
          detail: `Past-due AP (${formatLiquidityMoney(pastDueAp, ccy)}) cannot be covered while Total Liquidity is non-positive (${formatLiquidityMoney(effectiveTotalLiq, ccy)}).`,
          expectedValue: 25.0,
          actualValue: undefined,
          unit: "PCT",
          refs: refsOf("PAST_DUE_AP", "TOTAL_LIQ", "END_CASH"),
        });
      } else {
        const overhangPct = (pastDueAp / effectiveTotalLiq) * 100;
        const status: LiquidityAuditCheck["status"] = overhangPct > 50 ? "FAIL" : overhangPct > 25 ? "WARNING" : "PASS";
        pushCheck({
          kind: "LIQ_AP_OVERHANG_STRETCH",
          status,
          severity: status === "FAIL" ? "HIGH" : status === "WARNING" ? "MEDIUM" : "INFO",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Vendor Stretch / Past-Due AP Overhang (${pb.period})`,
          detail: `Past-due AP (${formatLiquidityMoney(pastDueAp, ccy)}) equals ${overhangPct.toFixed(1)}% of Total Liquidity (${formatLiquidityMoney(effectiveTotalLiq, ccy)}); Watch > 25%, Critical Stretch > 50%.`,
          expectedValue: 25.0,
          actualValue: overhangPct,
          variance: overhangPct - 25.0,
          unit: "PCT",
          refs: refsOf("PAST_DUE_AP", "TOTAL_LIQ", "END_CASH"),
        });
      }
    }

    if (debtServiceMaturity !== undefined && debtServiceMaturity > tol && effectiveTotalLiq !== undefined) {
      const floorCov = minLiqCov ?? minCashCov ?? 0;
      const cushionAboveFloor = effectiveTotalLiq - floorCov;
      if (cushionAboveFloor < 0 || debtServiceMaturity > Math.max(0, effectiveTotalLiq) * 0.6) {
        const status: LiquidityAuditCheck["status"] = cushionAboveFloor < 0 ? "FAIL" : "WARNING";
        pushCheck({
          kind: "LIQ_AP_OVERHANG_STRETCH",
          status,
          severity: status === "FAIL" ? "CRITICAL" : "MEDIUM",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `Debt Maturity / Principal Wall Liquidity Pressure (${pb.period})`,
          detail: `Scheduled debt maturity/principal of ${formatLiquidityMoney(debtServiceMaturity, ccy)} coincides with ${formatLiquidityMoney(cushionAboveFloor, ccy)} liquidity headroom vs floor (${formatLiquidityMoney(floorCov, ccy)}).`,
          expectedValue: floorCov,
          actualValue: effectiveTotalLiq,
          variance: cushionAboveFloor,
          unit: "MONEY",
          refs: refsOf("DEBT_MATURITY", "TOTAL_LIQ", "END_CASH"),
        });
      }
    }

    schedule.push({
      sheetName: tbl.sheetName,
      period: pb.period,
      currency: ccy,
      cadence,
      seqStep: pb.seqStep,
      isEpochDay: pb.isEpochDay,
      beginningCash,
      totalReceipts,
      receiptSubLinesSum,
      totalDisbursements,
      disbursementSubLinesSum,
      netOperatingCashFlow,
      financingCashFlow,
      debtServiceMaturity,
      endingCash,
      impliedEndingCash,
      revolverCommitment,
      borrowingBase,
      revolverDrawn,
      lettersOfCredit,
      availabilityBlock,
      revolverAvailability,
      totalLiquidity: effectiveTotalLiq,
      minCashCovenant: minCashCov,
      minLiquidityCovenant: minLiqCov,
      pastDueAp,
      stressDownside15Liquidity,
      stressSevere25Liquidity,
    });
  }

  // RT115-02: Compute TRUE liquidity burn from Total Liquidity change (NEVER masked by revolver draws!) + Operating Burn check!
  const firstSnap = schedule[0];
  const lastSnap = schedule[schedule.length - 1];
  const startingCash = firstSnap?.beginningCash ?? firstSnap?.endingCash;
  const endingHorizonCash = lastSnap?.endingCash;
  const avgOperatingBurn = opBurnPeriods > 0 ? opBurnSum / opBurnPeriods : undefined;

  let avgPeriodicNetBurn: number | undefined;
  const liqSeries = schedule.map((s) => s.totalLiquidity).filter((v): v is number => v !== undefined);
  const hasRevolverOrLiq = schedule.some((s) => s.revolverAvailability !== undefined || s.revolverDrawn !== undefined);
  if (hasRevolverOrLiq && liqSeries.length >= 2) {
    // True Total Liquidity depletion across the horizon (accounts for revolver draws consuming availability!)
    const startLiq = liqSeries[0]! + (firstSnap?.netOperatingCashFlow !== undefined ? -firstSnap.netOperatingCashFlow : 0);
    const totalDepletion = startLiq - liqSeries[liqSeries.length - 1]!;
    avgPeriodicNetBurn = totalDepletion / liqSeries.length;
  } else if (startingCash !== undefined && endingHorizonCash !== undefined) {
    avgPeriodicNetBurn = (startingCash - endingHorizonCash) / schedule.length;
  } else if (avgOperatingBurn !== undefined) {
    avgPeriodicNetBurn = avgOperatingBurn;
  }
  // If operating cash flow is burning cash while financing draws mask cash depletion, use max(avgPeriodicNetBurn, avgOperatingBurn) and emit warning!
  if (avgOperatingBurn !== undefined && avgOperatingBurn > tol && (avgPeriodicNetBurn === undefined || avgPeriodicNetBurn < avgOperatingBurn * 0.5) && finSupportSum > tol) {
    warnings.push(
      `Operating cash burn (${formatLiquidityMoney(avgOperatingBurn, ccy)}/${cadence === "WEEKLY" ? "wk" : "mo"}) is masked by ${formatLiquidityMoney(finSupportSum, ccy)} of financing/revolver inflows.`,
    );
    avgPeriodicNetBurn = Math.max(avgPeriodicNetBurn ?? 0, avgOperatingBurn);
  }

  let impliedRunwayPeriods: number | undefined;
  let isCashGenerative = false;
  const endLiqForRunway = lastSnap?.totalLiquidity ?? lastSnap?.endingCash;
  if (zeroLiquidityPeriod || zeroCashPeriod) {
    const idxZero = schedule.findIndex((s) => s.period === (zeroLiquidityPeriod ?? zeroCashPeriod));
    impliedRunwayPeriods = Math.max(0, idxZero);
  } else if (avgPeriodicNetBurn !== undefined && avgPeriodicNetBurn > 0 && endLiqForRunway !== undefined) {
    impliedRunwayPeriods = schedule.length + Math.max(0, endLiqForRunway / avgPeriodicNetBurn);
  } else if (avgPeriodicNetBurn !== undefined && avgPeriodicNetBurn <= 0) {
    impliedRunwayPeriods = Number.POSITIVE_INFINITY;
    isCashGenerative = true;
  }

  const critRunwayFloor = cadence === "WEEKLY" ? 8 : 3;
  const watchRunwayFloor = cadence === "WEEKLY" ? 13 : 6;
  if (zeroLiquidityPeriod || zeroCashPeriod || impliedRunwayPeriods !== undefined) {
    const isBreach = Boolean(zeroLiquidityPeriod || zeroCashPeriod) || (impliedRunwayPeriods !== undefined && impliedRunwayPeriods < critRunwayFloor);
    const isWatch = !isBreach && impliedRunwayPeriods !== undefined && Number.isFinite(impliedRunwayPeriods) && impliedRunwayPeriods < watchRunwayFloor;
    const status: LiquidityAuditCheck["status"] = isBreach ? "FAIL" : isWatch ? "WARNING" : "PASS";
    const runwayStr =
      impliedRunwayPeriods === undefined
        ? "N/A"
        : !Number.isFinite(impliedRunwayPeriods)
          ? "Cash-Generative (∞)"
          : `${impliedRunwayPeriods.toFixed(1)} ${unitLabel}`;
    pushCheck({
      kind: "LIQ_ZERO_CASH_RUNWAY",
      status,
      severity: status === "FAIL" ? "CRITICAL" : status === "WARNING" ? "MEDIUM" : "INFO",
      sheetName: tbl.sheetName,
      period: zeroLiquidityPeriod ?? zeroCashPeriod ?? minTotalLiquidityPeriod ?? lastSnap?.period ?? "Horizon",
      title: `Cash Runway & Liquidity Trough Analysis (${schedule.length} ${unitLabel})`,
      detail: `Trough Liquidity: ${minTotalLiquidity !== undefined ? `${formatLiquidityMoney(minTotalLiquidity, ccy)} (${minTotalLiquidityPeriod})` : "—"} · Zero-Cash Breach: ${zeroLiquidityPeriod ?? zeroCashPeriod ?? "None"} · Implied Runway: ${runwayStr} (Threshold >= ${watchRunwayFloor} ${unitLabel}).`,
      expectedValue: watchRunwayFloor,
      actualValue: impliedRunwayPeriods !== undefined && Number.isFinite(impliedRunwayPeriods) ? impliedRunwayPeriods : watchRunwayFloor,
      unit: "WEEKS",
      refs: minTotalLiquidityPeriod ? (refsByPeriod.get(minTotalLiquidityPeriod)?.get("TOTAL_LIQ") ?? refsByPeriod.get(minTotalLiquidityPeriod)?.get("END_CASH") ?? []) : [],
    });
  }

  // ASC 205-40 Downside Receipts Stress Tests (-15% & -25%) (RT115-16: exact per-period floor & aligned status!)
  if (downside15MinLiquidity !== undefined && severe25MinLiquidity !== undefined) {
    const status15: LiquidityAuditCheck["status"] =
      downside15MinLiquidity < 0 ? "FAIL" : downside15BreachPeriod ? "WARNING" : "PASS";
    pushCheck({
      kind: "LIQ_STRESS_GOING_CONCERN",
      status: status15,
      severity: status15 === "FAIL" ? "CRITICAL" : status15 === "WARNING" ? "MEDIUM" : "INFO",
      sheetName: tbl.sheetName,
      period: downside15BreachPeriod ?? lastSnap?.period ?? "Horizon",
      title: "ASC 205-40 Downside Stress Test (-15% Receipts Shock)",
      detail: `Applying a cumulative -15% receipts haircut yields trough liquidity of ${formatLiquidityMoney(downside15MinLiquidity, ccy)} vs covenant floor ${formatLiquidityMoney(downside15MinFloor, ccy)}${downside15BreachPeriod ? ` (first breaches in ${downside15BreachPeriod})` : " (survives stress cleanly)"}.`,
      expectedValue: downside15MinFloor,
      actualValue: downside15MinLiquidity,
      variance: downside15MinLiquidity - downside15MinFloor,
      unit: "MONEY",
      refs: downside15BreachPeriod ? (refsByPeriod.get(downside15BreachPeriod)?.get("TOTAL_LIQ") ?? refsByPeriod.get(downside15BreachPeriod)?.get("END_CASH") ?? []) : [],
    });

    const status25: LiquidityAuditCheck["status"] =
      severe25MinLiquidity < 0 || Boolean(severe25BreachPeriod) ? "WARNING" : "PASS";
    pushCheck({
      kind: "LIQ_STRESS_GOING_CONCERN",
      status: status25,
      severity: status25 === "WARNING" ? "MEDIUM" : "INFO",
      sheetName: tbl.sheetName,
      period: severe25BreachPeriod ?? lastSnap?.period ?? "Horizon",
      title: "Severe Stress Test (-25% Receipts Shock — Going-Concern Cushion)",
      detail: `Applying a severe -25% receipts shock yields trough liquidity of ${formatLiquidityMoney(severe25MinLiquidity, ccy)} vs covenant floor ${formatLiquidityMoney(severe25MinFloor, ccy)}${severe25BreachPeriod ? ` (breaches floor in ${severe25BreachPeriod})` : " (positive headroom retained)"}.`,
      expectedValue: severe25MinFloor,
      actualValue: severe25MinLiquidity,
      variance: severe25MinLiquidity - severe25MinFloor,
      unit: "MONEY",
      refs: severe25BreachPeriod ? (refsByPeriod.get(severe25BreachPeriod)?.get("TOTAL_LIQ") ?? refsByPeriod.get(severe25BreachPeriod)?.get("END_CASH") ?? []) : [],
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: LiquidityRunwayReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let penalty = 0;
  if (checks.length > 0) {
    const byKind = new Map<LiquidityCheckKind, LiquidityAuditCheck[]>();
    for (const c of checks) {
      if (!byKind.has(c.kind)) byKind.set(c.kind, []);
      byKind.get(c.kind)!.push(c);
    }
    for (const list of byKind.values()) {
      const kCrit = list.filter((c) => c.status === "FAIL" && c.severity === "CRITICAL").length;
      const kHigh = list.filter((c) => c.status === "FAIL" && c.severity !== "CRITICAL").length;
      const kWarn = list.filter((c) => c.status === "WARNING").length;
      if (kCrit > 0) penalty += 20 + Math.min(6, (kCrit + kHigh - 1) * 2);
      else if (kHigh > 0) penalty += 14 + Math.min(6, (kHigh - 1) * 2);
      else if (kWarn > 0) penalty += 6 + Math.min(4, (kWarn - 1) * 2);
    }
  }
  const liquidityScore = checks.length === 0 ? 0 : Math.max(0, Math.round(100 - penalty));

  const goingConcernRisk: LiquidityAuditMetrics["goingConcernRisk"] =
    checks.length === 0
      ? "N/A"
      : zeroLiquidityPeriod || zeroCashPeriod || covenantBreachCount > 0
        ? "CRITICAL"
        : (downside15MinLiquidity !== undefined && downside15MinLiquidity < 0) || (impliedRunwayPeriods !== undefined && impliedRunwayPeriods < critRunwayFloor)
          ? "HIGH"
          : warningCount > 0
            ? "ELEVATED"
            : "LOW";

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      cadence,
      currency: ccy,
      startingCash,
      endingHorizonCash,
      minEndingCash,
      minEndingCashPeriod,
      minTotalLiquidity,
      minTotalLiquidityPeriod,
      zeroCashPeriod,
      zeroLiquidityPeriod,
      avgPeriodicNetBurn,
      avgOperatingBurn,
      isCashGenerative,
      impliedRunwayPeriods,
      downside15MinLiquidity,
      severe25MinLiquidity,
      covenantBreachCount,
      goingConcernRisk,
      liquidityScore,
      liquidityGrade: checks.length === 0 ? "N/A" : scoreToLiquidityGrade(liquidityScore),
    },
    schedule,
    checks,
    warnings,
  };
}

export function renderLiquidityRunwayMarkdown(
  report: LiquidityRunwayReport,
  engagement?: EngagementMetadata,
): string {
  const escMd = (v: unknown): string =>
    String(v ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/`/g, "\\`")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .trim();

  const m = report.metrics;
  const safeCcy = escMd(m.currency || "USD");
  const uLabel = m.cadence === "WEEKLY" ? "wks" : "mos";
  const runwayTxt =
    m.impliedRunwayPeriods === undefined
      ? "—"
      : !Number.isFinite(m.impliedRunwayPeriods)
        ? "Cash-Generative (∞)"
        : `${m.impliedRunwayPeriods.toFixed(1)} ${uLabel}`;

  const lines: string[] = [
    "# Crossfoot Institutional 13-Week Direct Cash Flow & Liquidity Runway Audit Memo",
    "",
    `- **Client / Target:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period / Scope:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **Liquidity Score & Going-Concern Risk:** **${m.liquidityScore}/100 (Grade ${m.liquidityGrade})** · Risk **${m.goingConcernRisk}** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} ${uLabel})`,
    `- **Key Telemetry:** Trough Liquidity ${m.minTotalLiquidity !== undefined ? `${escMd(formatLiquidityMoney(m.minTotalLiquidity, safeCcy))} (${escMd(m.minTotalLiquidityPeriod)})` : "—"} · Runway ${runwayTxt} · Covenant Breaches ${m.covenantBreachCount} · -15% Stress Trough ${m.downside15MinLiquidity !== undefined ? escMd(formatLiquidityMoney(m.downside15MinLiquidity, safeCcy)) : "—"}`,
  );
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Notes & Warnings");
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  lines.push(
    "",
    "## Liquidity & Direct Cash Flow Checks",
    "| ID | Period | Check | Expected / Floor | Actual | Status |",
    "| --- | --- | --- | ---: | ---: | :---: |",
  );

  const fmtVal = (v: number | undefined, u: LiquidityAuditCheck["unit"], c: string) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    if (u === "PCT") return `${v.toFixed(1)}%`;
    if (u === "WEEKS") return `${v.toFixed(1)} ${uLabel}`;
    if (u === "RATIO") return `${v.toFixed(2)}×`;
    return formatLiquidityMoney(v, c);
  };
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.period)} | ${escMd(c.title)} | ${escMd(fmtVal(c.expectedValue, c.unit, c.currency || safeCcy))} | ${escMd(fmtVal(c.actualValue, c.unit, c.currency || safeCcy))} | **${c.status}** |`,
    );
  }
  return lines.join("\n");
}
