/**
 * Crossfoot v12.6.0 (100-Pillar IC Deal-Room [100×1%=100% EXACT!!] · 1,390 Canonical Functions!)
 * Platform Super-Engine #4: Institutional Board Deck & Earnings Release Narrative-to-Model
 * Fact-Check & Claim Verification Engine
 *
 * Hardened against Round 116 Independent Staff Red-Team Audit (RT116-01..RT116-23):
 *  - Abbreviation-safe sentence splitting (preserves Adj. EBITDA, vs., U.S., Inc., Corp., etc.)
 *  - Anchored margin lookahead (never drops "$385M (35% margin)" or adjacent revenue + margin clauses)
 *  - Locale-aware EU decimal parsing & inlineSuffixScaled guard (no 1,000,000× double-scaling on CSV/XLSX!)
 *  - Negative monetary claims ("-$45M", "($25M)", "Net loss of $45M", "Operating loss of $30M", "Net cash of $50M")
 *  - Positional multi-period binding ("In FY 2024...; in FY 2025...", "from $1.00B in FY 2024 to $1.10B in FY 2025", "2024 revenue", "Full-year 2024")
 *  - Authoritative formula EVAL_ERROR / stale cachedValue skip + warning
 *  - Strict classifyTruthRow ratio/supplemental exclusions, ISO prefixes (CAD/AUD/HKD/INR/JPY), flat YoY, margin % delta, NaN-safe tolerances, PDF [p.N] citations & zero-claim halfUlp guard
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type NarrativeClaimKind =
  | "NFC_MONEY_CLAIM"
  | "NFC_MARGIN_PCT_CLAIM"
  | "NFC_GROWTH_YOY_CLAIM"
  | "NFC_MULTIPLE_RATIO_CLAIM"
  | "NFC_BASIS_POINT_DELTA_CLAIM"
  | "NFC_UNVERIFIED_CLAIM";

export interface NarrativeModelRef {
  sheet: string;
  address: string;
  label: string;
}

export interface NarrativeFactCheckItem {
  id: string;
  kind: NarrativeClaimKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sourceLocation: string;
  period: string;
  metricKey: string;
  metricLabel: string;
  currency: string;
  claimText: string;
  claimedValue: number;
  modelValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "BPS";
  detail: string;
  refs: NarrativeModelRef[];
}

export interface ModelTruthSnapshot {
  period: string;
  currency: string;
  revenue?: number;
  grossProfit?: number;
  operatingIncome?: number;
  adjEbitda?: number;
  netIncome?: number;
  cfo?: number;
  capex?: number;
  fcf?: number;
  cash?: number;
  totalDebt?: number;
  netDebt?: number;
  interestExpense?: number;
  arr?: number;
  grossMarginPct?: number;
  opMarginPct?: number;
  ebitdaMarginPct?: number;
  netMarginPct?: number;
  fcfMarginPct?: number;
  netLeverageX?: number;
  totalLeverageX?: number;
  interestCoverageX?: number;
}

export interface NarrativeFactCheckMetrics {
  totalClaims: number;
  verifiedPass: number;
  contradictionsFail: number;
  unverifiedWatch: number;
  primaryPeriod?: string;
  currency: string;
  factCheckScore: number;
  factCheckGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface NarrativeFactCheckReport {
  sourceName: string;
  narrativeSourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: NarrativeFactCheckMetrics;
  modelTruth: ModelTruthSnapshot[];
  checks: NarrativeFactCheckItem[];
  warnings: string[];
}

export interface NarrativeFactCheckInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  narrativeText?: string;
  sourceName?: string;
  narrativeSourceName?: string;
}

export interface NarrativeFactCheckOptions {
  currency?: string;
  moneyTolerancePct?: number;
  pctTolerancePp?: number;
  bpsTolerance?: number;
  multipleToleranceX?: number;
}

type TruthKey =
  | "REVENUE"
  | "COGS"
  | "GROSS_PROFIT"
  | "OP_INCOME"
  | "DA"
  | "ADJ_EBITDA"
  | "INTEREST_EXP"
  | "PRETAX_INCOME"
  | "INCOME_TAX"
  | "NET_INCOME"
  | "CFO"
  | "CAPEX"
  | "FCF"
  | "CASH"
  | "TOTAL_DEBT"
  | "NET_DEBT"
  | "ARR"
  | "BACKLOG";

interface TruthCell {
  value: number;
  ref: NarrativeModelRef;
  priority: number;
  additive?: boolean;
  sourceRefs: NarrativeModelRef[];
}

interface PeriodTruthBucket {
  period: string;
  seriesKey: "FY" | "Q" | "H";
  seqStep: number;
  seq: number;
  isForecast: boolean;
  fields: Map<TruthKey, TruthCell>;
}

export function formatFactCheckMoney(val: number, ccy = "USD"): string {
  const c = (ccy || "USD").toUpperCase();
  const sym = c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" ? "¥" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "CHF" ? "CHF " : `${c} `;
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
  if (/(?:^|[\s(+-])\$(?=\s*(?:in\b|millions?|billions?|thousands?|mm\b|mn\b|bn\b|m\b|b\b|k\b|\d))/i.test(text)) return "USD";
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
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud)?\s*(?:billions?|bn|b)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:billions?|bn)\b/i.test(cleaned)) return 1e9;
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud)?\s*(?:millions?|mm|mn|m)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:millions?|mm|mn)\b/i.test(cleaned)) return 1e6;
    if (/\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud)?\s*(?:thousands?|000s?|k)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud)\s*(?:thousands?|000s?)\b/i.test(cleaned)) return 1e3;
  }
  return undefined;
}

function detectPeriodHeader(raw: string): {
  label: string;
  seriesKey: "FY" | "Q" | "H";
  seqStep: number;
  seq: number;
  isForecast: boolean;
} | null {
  const s = raw.trim().replace(/\s+/g, " ");
  if (!s || s.length > 64) return null;
  if (/\b(?:vs\.?|var(?:iance)?|change|yoy|qoq|delta|diff|bps|%|budget|plan|target)\b/i.test(s)) return null;
  const isF = (tok?: string) => Boolean(tok && /^(?:[efp]|est\.?|estimate|proj\.?|projected|forecast)$/i.test(tok.trim()));

  const yrEnd = s.match(/^(?:(?:fiscal\s+)?year\s+ended|twelve\s+months?\s+ended)\s+[a-z]+\.?\s+\d{1,2},?\s+(\d{4})(?:\s*\(?([AEFP])\)?)?$/i);
  if (yrEnd) {
    const yr = Number(yrEnd[1]);
    const f = isF(yrEnd[2]);
    if (yr >= 1990 && yr <= 2100) return { label: f ? `FY ${yr}E` : `FY ${yr}`, seriesKey: "FY", seqStep: yr, seq: yr * 100 + 50 + (f ? 1 : 0), isForecast: f };
  }
  const q1 = s.match(/^(?:(?:Q([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})([AEFP])?)|(?:([1-4])Q\s*['’]?(?:FY\s*)?(\d{2,4})([AEFP])?)|(?:(?:FY\s*)?['’]?(\d{2,4})\s*Q([1-4])([AEFP])?))$/i);
  if (q1) {
    const q = Number(q1[1] ?? q1[4] ?? q1[8]);
    let yr = Number(q1[2] ?? q1[5] ?? q1[7]);
    const f = isF(q1[3] ?? q1[6] ?? q1[9]);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) return { label: f ? `Q${q} ${yr}E` : `Q${q} ${yr}`, seriesKey: "Q", seqStep: yr * 4 + (q - 1), seq: yr * 100 + q * 10 + (f ? 1 : 0), isForecast: f };
  }
  const h1 = s.match(/^(?:(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})([AEFP])?|(?:FY\s*)?(\d{4})\s*(?:([12])H|H([12]))([AEFP])?)$/i);
  if (h1) {
    const h = Number(h1[1] ?? h1[2] ?? h1[6] ?? h1[7]);
    let yr = Number(h1[3] ?? h1[5]);
    const f = isF(h1[4] ?? h1[8]);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) return { label: f ? `H${h} ${yr}E` : `H${h} ${yr}`, seriesKey: "H", seqStep: yr * 2 + (h - 1), seq: yr * 100 + h * 20 + (f ? 1 : 0), isForecast: f };
  }
  const fy = s.match(/^(?:(?:FY|CY|Fiscal\s+Year)\s*['’]?(\d{2,4})([AEFP])?|(\d{4})([AEFP])?)$/i);
  if (fy) {
    let yr = Number(fy[1] ?? fy[3]);
    const f = isF(fy[2] ?? fy[4]);
    if (yr < 100) yr += 2000;
    if (yr >= 1990 && yr <= 2100) return { label: f ? `FY ${yr}E` : `FY ${yr}`, seriesKey: "FY", seqStep: yr, seq: yr * 100 + 50 + (f ? 1 : 0), isForecast: f };
  }
  return null;
}

// RT116-09: Exclude ratio/supplemental rows (FCF conversion, Total debt / EBITDA, Cash paid for taxes, Other operating income, OIBDA)!
function classifyTruthRow(rawLabel: string): { key: TruthKey; priority: number; additive?: boolean } | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 140) return null;
  if (/%|\b(?:margin|ratio|growth|change|yoy|qoq|bps|per\s+share|eps|multiple|days|dso|dio|turns?|turnover)\b/i.test(low)) return null;

  if (/\b(?:total\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?revenues?|net\s+(?:revenues?|sales))\b/i.test(low) || /^\s*(?:revenues?|sales)\s*(?:\([^)]*\))?$/i.test(low)) {
    return { key: "REVENUE", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:cost\s+of\s+(?:goods\s+sold|revenues?|sales|services)|\bcogs\b)\b/i.test(low)) return { key: "COGS", priority: 5 };
  if (/\bgross\s+profit\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 5 };
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/\/|\b(?:ev|debt|leverage|coverage|conversion|reconciliation)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 5 : 3 };
  }
  if (
    /\b(?:operating\s+(?:income|profit|loss|earnings?)|(?:income|profit|loss)\s+from\s+operations|\bebit\b)\b/i.test(low) &&
    !/non-?operating\b/i.test(low) &&
    !/\b(?:other|before\s+depreciation)\b/i.test(low) &&
    !/\/|\b(?:ebitda|cash\s+flow|expenses?)\b/i.test(low)
  ) {
    return { key: "OP_INCOME", priority: 5 };
  }
  if (/\b(?:total\s+)?(?:depreciation(?:\s*(?:&|and)\s*amort(?:ization|\.)?)?|d\s*&\s*a)\b/i.test(low) && !/\baccumulated\b/i.test(low)) {
    return { key: "DA", priority: 5 };
  }
  if (/\b(?:interest\s+expense(?:,?\s*net)?|net\s+interest\s+expense|cash\s+interest)\b/i.test(low) && !/\b(?:coverage|paid)\b/i.test(low)) {
    return { key: "INTEREST_EXP", priority: 5 };
  }
  if (/\b(?:income\s+before\s+(?:income\s+)?taxes|pre-?tax\s+income|earnings\s+before\s+taxes|\bebt\b)\b/i.test(low)) {
    return { key: "PRETAX_INCOME", priority: 5 };
  }
  if (/\b(?:(?:provision\s+for\s+)?income\s+tax(?:es|\s+expense)?)\b/i.test(low) && !/\b(?:rate|payable|deferred|receivable|cash\s+paid|paid)\b/i.test(low)) {
    return { key: "INCOME_TAX", priority: 5 };
  }
  if (/\b(?:net\s+(?:income|earnings|profit|loss)|net\s+(?:income|loss)\s+attributable)\b/i.test(low) && !/\b(?:before|pre-?tax|operating)\b/i.test(low)) {
    return { key: "NET_INCOME", priority: 5 };
  }
  if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:flows?\s+)?(?:provided\s+by|used\s+in|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low)) {
    return { key: "CFO", priority: 5 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/\/|\bconversion\b/i.test(low)) return { key: "FCF", priority: 5 };
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b|purchases?\s+of\s+property)\b/i.test(low)) return { key: "CAPEX", priority: 5 };
  if (/\b(?:cash\s+(?:&|and)\s+(?:cash\s+)?equivalents(?:\s+and\s+marketable\s+securities)?|unrestricted\s+cash|ending\s+cash|total\s+cash)\b/i.test(low) || /^\s*cash\s*(?:\([^)]*\))?$/i.test(low)) {
    return { key: "CASH", priority: 5 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|leverage)\b/i.test(low)) return { key: "NET_DEBT", priority: 5 };
  if (/\b(?:total\s+debt|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:ebitda|leverage|equity|assets|capital)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 5 };
  }
  if (/\b(?:long-?term\s+debt|short-?term\s+debt|current\s+portion\s+of\s+(?:long-?term\s+)?debt)\b/i.test(low) && !/\/|\b(?:ebitda|leverage)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4, additive: true };
  }
  if (/\b(?:annual\s+recurring\s+revenue|ending\s+arr|\barr\b)\b/i.test(low)) return { key: "ARR", priority: 5 };
  if (/\b(?:total\s+backlog|remaining\s+performance\s+obligations?|\brpo\b|backlog)\b/i.test(low)) return { key: "BACKLOG", priority: 5 };
  return null;
}

// RT116-03: Locale-aware EU/US decimal parsing (handles "1.250,50", "250,25", "1,250.50")!
function parseNumCell(raw: string, euLocale = false): { value: number; hasInlineMult: boolean } | null {
  const s0 = raw.trim();
  if (!s0 || s0 === "-" || s0 === "—" || /^n\/?a$/i.test(s0) || s0.endsWith("%")) return null;
  const ccyRe = /^(?:US\$|C\$|A\$|HK\$|CHF|EUR|GBP|JPY|INR|CAD|AUD|USD|[$€£¥₹])\s*/i;
  let s = s0;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) { neg = true; s = s.slice(1, -1).trim(); }
  s = s.replace(ccyRe, "");
  if (s.startsWith("-")) { neg = !neg; s = s.slice(1).trim(); }
  else if (s.startsWith("+")) s = s.slice(1).trim();
  s = s.replace(ccyRe, "");
  let mult = 1;
  let hasInlineMult = false;
  const m = s.match(/^([0-9.,\s]+)\s*(bn|b|mm|mn|m|k)\b$/i);
  if (m) {
    s = m[1]!.trim();
    const u = m[2]!.toLowerCase();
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
  const n = Number(s);
  return Number.isFinite(n) ? { value: (neg ? -1 : 1) * n * mult, hasInlineMult } : null;
}

function extractWorkbookTruth(wb: XlsxWorkbookModel, overrideCcy?: string): { currency: string; buckets: PeriodTruthBucket[]; warnings: string[] } {
  const warnings: string[] = [];
  const periodMap = new Map<string, PeriodTruthBucket>();
  let primaryScale = 1;
  let detectedCcy = overrideCcy?.toUpperCase();

  interface Cand {
    name: string;
    grid: Map<number, Map<number, { raw: string; num?: number; inlineSuffixScaled: boolean; evalError: boolean; addr: string }>>;
    maxRow: number;
    maxCol: number;
    periodRow: number;
    periodCols: Array<{ col: number; label: string; seriesKey: "FY" | "Q" | "H"; seqStep: number; seq: number; isForecast: boolean }>;
    explicitScale?: number;
    sheetCcy?: string;
    isEu: boolean;
  }
  const cands: Cand[] = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<number, Map<number, { raw: string; num?: number; inlineSuffixScaled: boolean; evalError: boolean; addr: string }>>();
    let maxRow = 0;
    let maxCol = 0;
    let euHits = 0;
    let usHits = 0;
    for (const [addr, cell] of sheet.cells.entries()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      // RT116-08: Never fall back to stale numeric cachedValue when formula failed with EVAL_ERROR!
      const isErr = cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR";
      const rv = isErr ? undefined : (cell.evaluatedValue ?? cell.cachedValue);
      const raw = rv === null || rv === undefined ? "" : String(rv);
      if (raw) {
        const tr = raw.trim().replace(/^[($€£¥₹+-]+|[)]+$/g, "").trim();
        if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(tr) || /^\d+,\d{1,2}$/.test(tr)) euHits++;
        else if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(tr) || /^\d{1,3}(?:,\d{3})+$/.test(tr)) usHits++;
      }
      if (!grid.has(cell.row)) grid.set(cell.row, new Map());
      grid.get(cell.row)!.set(cell.col, {
        raw,
        num: typeof rv === "number" && Number.isFinite(rv) ? rv : undefined,
        inlineSuffixScaled: Boolean(cell.inlineSuffixScaled),
        evalError: isErr,
        addr,
      });
    }
    let periodRow = -1;
    let periodCols: Cand["periodCols"] = [];
    for (let r = 1; r <= Math.min(maxRow, 30); r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const found: Cand["periodCols"] = [];
      for (let c = 1; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell) continue;
        const p = detectPeriodHeader(cell.raw);
        if (p) found.push({ col: c, ...p });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        periodRow = r;
      }
    }
    if (periodCols.length === 0) continue;
    const pre: string[] = [];
    for (let r = 1; r < periodRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      pre.push([...rm.values()].map((x) => x.raw).filter(Boolean).join(" "));
    }
    const banner = `${sheet.name.replace(/[_-]+/g, " ")} ${pre.join(" ")}`;
    const explicitScale = detectScale(banner);
    const sheetCcy = detectCurrency(banner);
    if (primaryScale === 1 && explicitScale && explicitScale !== 1) primaryScale = explicitScale;
    if (!detectedCcy && sheetCcy) detectedCcy = sheetCcy;
    const isEu = euHits > usHits && euHits >= 1;
    cands.push({ name: sheet.name, grid, maxRow, maxCol, periodRow, periodCols, explicitScale, sheetCcy, isEu });
  }

  for (const cand of cands) {
    const sheetScale = cand.explicitScale ?? primaryScale;
    const firstCol = Math.min(...cand.periodCols.map((p) => p.col));
    for (let r = cand.periodRow + 1; r <= cand.maxRow; r++) {
      const rm = cand.grid.get(r);
      if (!rm) continue;
      const parts: string[] = [];
      for (let c = 1; c < firstCol; c++) {
        const cell = rm.get(c);
        if (cell?.raw?.trim()) parts.push(cell.raw.trim());
      }
      const label = parts.join(" ").trim();
      if (!label) continue;
      const cls = classifyTruthRow(label);
      if (!cls) continue;
      const rowScale = detectScale(label) ?? sheetScale;

      for (const pc of cand.periodCols) {
        const cell = rm.get(pc.col);
        if (!cell) continue;
        if (cell.evalError) {
          warnings.push(`Skipped broken formula cell ${cand.name}!${cell.addr} (${label}, ${pc.label}) in authoritative workbook.`);
          continue;
        }
        // RT116-04: Never multiply by rowScale when cell.inlineSuffixScaled is already true!
        const val =
          cell.num !== undefined
            ? cell.inlineSuffixScaled
              ? cell.num
              : cell.num * rowScale
            : (() => {
                const p = parseNumCell(cell.raw, cand.isEu);
                if (!p) return undefined;
                return p.hasInlineMult ? p.value : p.value * rowScale;
              })();
        if (val === undefined || !Number.isFinite(val)) continue;
        if (!periodMap.has(pc.label)) {
          periodMap.set(pc.label, { period: pc.label, seriesKey: pc.seriesKey, seqStep: pc.seqStep, seq: pc.seq, isForecast: pc.isForecast, fields: new Map() });
        }
        const pb = periodMap.get(pc.label)!;
        const ref: NarrativeModelRef = { sheet: cand.name, address: cell.addr, label };
        const next: TruthCell = { value: val, ref, priority: cls.priority, additive: cls.additive, sourceRefs: [ref] };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, next);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, next);
        else if (cls.priority === existing.priority && cls.additive && existing.additive && existing.ref.sheet === next.ref.sheet) {
          existing.value += next.value;
          existing.sourceRefs = [...existing.sourceRefs, ref];
        }
      }
    }
  }

  return {
    currency: (detectedCcy || "USD").toUpperCase(),
    buckets: [...periodMap.values()].sort((a, b) => a.seq - b.seq),
    warnings,
  };
}

interface ParsedProseClaim {
  kind: Exclude<NarrativeClaimKind, "NFC_UNVERIFIED_CLAIM">;
  metricKey: string;
  metricLabel: string;
  claimedValue: number;
  displayRoundingHalfUlp: number;
  currency?: string;
  explicitPeriod?: string;
  direction?: "UP" | "DOWN";
  claimText: string;
  sourceLocation: string;
}

interface PeriodSpan {
  index: number;
  end: number;
  period: string;
}

// RT116-06 & RT116-07: Extract ALL explicit period mentions with positions ("FY 2024", "Q4'25", "Full-year 2024", "2024 revenue", "in 2024")!
function findPeriodSpans(text: string): PeriodSpan[] {
  const spans: PeriodSpan[] = [];
  const push = (index: number, len: number, period: string) => {
    if (!spans.some((s) => index >= s.index && index < s.end)) {
      spans.push({ index, end: index + len, period });
    }
  };
  for (const m of text.matchAll(/\b(?:Q([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})([AEFP])?|([1-4])Q\s*['’]?(\d{2,4})([AEFP])?)\b/gi)) {
    const qn = Number(m[1] ?? m[4]);
    let yr = Number(m[2] ?? m[5]);
    const suf = m[3] ?? m[6];
    if (yr < 100) yr += 2000;
    const isF = Boolean(suf && /[efp]/i.test(suf));
    if (yr >= 1990 && yr <= 2100) push(m.index!, m[0]!.length, isF ? `Q${qn} ${yr}E` : `Q${qn} ${yr}`);
  }
  for (const m of text.matchAll(/\b(?:FY|CY|fiscal\s+year|full[- ]year)\s*['’]?(\d{2,4})([AEFP])?\b/gi)) {
    let yr = Number(m[1]);
    if (yr < 100) yr += 2000;
    const isF = Boolean(m[2] && /[efp]/i.test(m[2]));
    if (yr >= 1990 && yr <= 2100) push(m.index!, m[0]!.length, isF ? `FY ${yr}E` : `FY ${yr}`);
  }
  for (const m of text.matchAll(/\bin\s+(20\d{2})([AEFP])?\b/gi)) {
    const yr = Number(m[1]);
    const isF = Boolean(m[2] && /[efp]/i.test(m[2]));
    push(m.index!, m[0]!.length, isF ? `FY ${yr}E` : `FY ${yr}`);
  }
  for (const m of text.matchAll(/\b(20\d{2})([AEFP])?\s+(?:total\s+|net\s+|adj(?:usted)?\.?\s+)?(?:revenues?|sales|ebitda|gross|operating|net\s+income|net\s+loss|fcf|free\s+cash|capex|arr|backlog|results?)\b/gi)) {
    const yr = Number(m[1]);
    const isF = Boolean(m[2] && /[efp]/i.test(m[2]));
    push(m.index!, 4, isF ? `FY ${yr}E` : `FY ${yr}`);
  }
  return spans.sort((a, b) => a.index - b.index);
}

// RT116-06: Positionally bind each claim to its local period (supports multi-period sentences cleanly!)
function resolveClaimPeriod(claimStart: number, claimEnd: number, spans: PeriodSpan[], text: string): string | undefined {
  if (spans.length === 0) return undefined;
  // 1. Period directly inside the claim match itself (e.g., "Revenue of $1.10B in FY 2025")
  const inside = spans.find((s) => s.index >= claimStart && s.end <= claimEnd + 16 && !/[;,]/.test(text.slice(claimEnd, s.index)));
  if (inside) return inside.period;
  // 2. Immediately trailing period in the same clause (within 24 chars, before any semicolon/comma/conjunction)
  const trailing = spans.find((s) => s.index >= claimEnd && s.index - claimEnd <= 24 && !/[;]|,\s+(?:and|while|up\s+from|down\s+from)\b/i.test(text.slice(claimEnd, s.index)));
  if (trailing) return trailing.period;
  // 3. Nearest preceding period in the same clause/sentence (do NOT cross a semicolon from an earlier clause unless no local period exists)
  const preceding = [...spans].reverse().find((s) => s.end <= claimStart && !/;/.test(text.slice(s.end, claimStart)));
  if (preceding) return preceding.period;
  // 4. Fallback only if the entire sentence mentions exactly ONE period!
  return spans.length === 1 ? spans[0]!.period : undefined;
}

// RT116-01: Abbreviation-safe sentence splitter (NEVER splits "Adj. EBITDA", "Q4 vs. Q3", "U.S. Revenue", "Inc. reported"!)
function splitSentencesSafe(line: string): string[] {
  const abbrs = /\b(?:Adj|Est|Proj|Approx|vs|v|U\.S|U\.K|E\.U|Inc|Corp|Ltd|Co|No|YoY|QoQ|MoM|e\.g|i\.e|p|pp|Fig|Ref|Mr|Ms|Dr|St|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)\.$/i;
  const out: string[] = [];
  let start = 0;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i]!;
    if ((ch === "." || ch === "!" || ch === "?") && i + 2 < line.length && /\s/.test(line[i + 1]!)) {
      let nextIdx = i + 1;
      while (nextIdx < line.length && /\s/.test(line[nextIdx]!)) nextIdx++;
      if (nextIdx < line.length && /[A-Z0-9$€£¥]/.test(line[nextIdx]!)) {
        const prefix = line.slice(start, i + 1);
        if (ch === "." && abbrs.test(prefix)) continue;
        out.push(prefix.trim());
        start = nextIdx;
        i = nextIdx - 1;
      }
    }
  }
  const tail = line.slice(start).trim();
  if (tail) out.push(tail);
  return out;
}

// RT116-05, RT116-15 & RT116-22: Parse signed/parenthesized prose money with CAD/AUD/HKD/INR/JPY & zero-claim halfUlp guard!
function parseProseMoney(
  openParen: string,
  preSign: string,
  ccySym: string,
  postSign: string,
  rawNum: string,
  rawUnit: string,
  closeParen: string,
): { value: number; halfUlp: number; currency?: string } | null {
  const cleaned = rawNum.replace(/,/g, "");
  const num = Number(cleaned);
  if (!Number.isFinite(num)) return null;
  const u = (rawUnit || "").toLowerCase().trim();
  let mult = 1;
  if (u === "b" || u === "bn" || u.startsWith("billion")) mult = 1e9;
  else if (u === "m" || u === "mm" || u === "mn" || u.startsWith("million")) mult = 1e6;
  else if (u === "k" || u.startsWith("thousand")) mult = 1e3;
  const decPart = cleaned.includes(".") ? cleaned.split(".")[1]!.length : 0;
  // RT116-22: Prevent "$0B" from getting a giant ±$500M halfUlp tolerance!
  const halfUlp = num === 0 && mult >= 1e6 ? Math.min(500_000, 0.5 * Math.pow(10, -decPart) * mult) : 0.5 * Math.pow(10, -decPart) * mult;
  let neg = false;
  if (openParen && closeParen) neg = !neg;
  if (preSign === "-") neg = !neg;
  if (postSign === "-") neg = !neg;
  const currency = detectCurrency(`${ccySym.trim()} 1`) ?? (ccySym.includes("$") ? "USD" : undefined);
  return { value: (neg ? -1 : 1) * num * mult, halfUlp, currency };
}

function extractClaimsFromText(text: string, sourcePrefix = "Narrative"): ParsedProseClaim[] {
  const claims: ParsedProseClaim[] = [];
  const rawLines = text.split(/\r?\n/);

  const moneyMetrics: Array<{ key: TruthKey; label: string; re: string; invertPositive?: boolean }> = [
    { key: "ADJ_EBITDA", label: "Adj. EBITDA", re: "(?:adjusted|adj\\.?)\\s+ebitda|\\bebitda\\b" },
    { key: "GROSS_PROFIT", label: "Gross Profit", re: "gross\\s+profit" },
    { key: "OP_INCOME", label: "Operating Loss", re: "operating\\s+loss", invertPositive: true },
    { key: "OP_INCOME", label: "Operating Income", re: "operating\\s+(?:income|profit)|\\bebit\\b" },
    { key: "NET_INCOME", label: "Net Loss", re: "net\\s+loss", invertPositive: true },
    { key: "NET_INCOME", label: "Net Income", re: "net\\s+(?:income|earnings|profit)" },
    { key: "FCF", label: "Free Cash Flow", re: "free\\s+cash\\s+flow|\\bfcf\\b" },
    { key: "CFO", label: "Operating Cash Flow", re: "operating\\s+cash\\s+flow|cash\\s+from\\s+operations|\\bcfo\\b" },
    { key: "CAPEX", label: "CapEx", re: "capital\\s+expenditures?|\\bcapex\\b" },
    { key: "NET_DEBT", label: "Net Cash", re: "net\\s+cash", invertPositive: true },
    { key: "NET_DEBT", label: "Net Debt", re: "net\\s+debt" },
    { key: "TOTAL_DEBT", label: "Total Debt", re: "total\\s+debt|gross\\s+debt" },
    { key: "CASH", label: "Cash & Equivalents", re: "cash\\s+(?:and|&)\\s+(?:cash\\s+)?equivalents|unrestricted\\s+cash|ending\\s+cash|cash\\s+balance" },
    { key: "ARR", label: "ARR", re: "annual\\s+recurring\\s+revenue|\\barr\\b" },
    { key: "BACKLOG", label: "Backlog / RPO", re: "total\\s+backlog|\\bbacklog\\b|\\brpo\\b" },
    { key: "REVENUE", label: "Revenue", re: "(?:total\\s+|net\\s+)?(?:revenues?|sales)" },
  ];

  const marginMetrics: Array<{ key: string; label: string; re: string }> = [
    { key: "GROSS_MARGIN", label: "Gross Margin", re: "gross\\s+(?:profit\\s+)?margin" },
    { key: "EBITDA_MARGIN", label: "Adj. EBITDA Margin", re: "(?:(?:adjusted|adj\\.?)\\s+)?ebitda\\s+margin" },
    { key: "OP_MARGIN", label: "Operating Margin", re: "(?:operating|ebit)\\s+margin" },
    { key: "NET_MARGIN", label: "Net Profit Margin", re: "net\\s+(?:income\\s+|profit\\s+)?margin" },
    { key: "FCF_MARGIN", label: "FCF Margin", re: "(?:free\\s+cash\\s+flow|fcf)\\s+margin" },
    { key: "EFFECTIVE_TAX_RATE", label: "Effective Tax Rate", re: "effective\\s+tax\\s+rate" },
  ];

  const multipleMetrics: Array<{ key: string; label: string; re: string }> = [
    { key: "NET_LEVERAGE", label: "Net Leverage", re: "net\\s+(?:debt\\s+to\\s+ebitda|debt\\/ebitda|leverage)" },
    { key: "TOTAL_LEVERAGE", label: "Total Leverage", re: "(?:total|gross)\\s+(?:debt\\s+to\\s+ebitda|debt\\/ebitda|leverage)|debt-?to-?ebitda" },
    { key: "INTEREST_COVERAGE", label: "Interest Coverage", re: "interest\\s+coverage(?:\\s+ratio)?" },
  ];

  const CCY_GROUP = "(US\\$|C\\$|A\\$|HK\\$|USD\\s+|EUR\\s+|GBP\\s+|CHF\\s+|CAD\\s+|AUD\\s+|HKD\\s+|INR\\s+|JPY\\s+|[$€£¥₹])";
  const MONEY_TOKEN = `(\\()?\\s*([+-]?)\\s*${CCY_GROUP}\\s*([+-]?)(\\d[\\d,]*(?:\\.\\d+)?)\\s*(billions?|bn|b|millions?|mm|mn|m|thousands?|k)?\\b\\s*(\\))?`;

  for (let li = 0; li < rawLines.length; li++) {
    let line = rawLines[li]!.trim();
    if (!line) continue;
    // RT116-18: Preserve PDF page citations from `[p.N] ...`!
    let loc = `${sourcePrefix} L${li + 1}`;
    const pdfPageM = line.match(/^\[p\.(\d+)\]\s+/);
    if (pdfPageM) {
      loc = `${sourcePrefix} p.${pdfPageM[1]}`;
      line = line.slice(pdfPageM[0]!.length).trim();
    }

    const sentences = splitSentencesSafe(line);
    for (const s of sentences) {
      if (s.length < 6) continue;
      const spans = findPeriodSpans(s);

      // 1. Basis-Point Delta Claims + Margin % Delta Claims ("Gross margin expanded 150 bps", "Gross margin expanded 1.5%")
      for (const mm of marginMetrics) {
        const bpsRe = new RegExp(`(?:${mm.re})\\s+(?:expanded|improved|increased|grew|rose|up|contracted|declined|decreased|fell|compressed|down)(?:\\s+by)?\\s+(\\d+(?:\\.\\d+)?)\\s*(bps|basis\\s+points?|pp|percentage\\s+points?|%(?!\\s+to\\b))`, "gi");
        for (const m of s.matchAll(bpsRe)) {
          const snippet = m[0]!;
          const isDown = /\b(?:contracted|declined|decreased|fell|compressed|down)\b/i.test(snippet);
          const rawVal = Number(m[1]);
          const unitTok = (m[2] ?? "").toLowerCase();
          if (!Number.isFinite(rawVal)) continue;
          const bpsVal = unitTok.startsWith("bp") || unitTok.startsWith("basis") ? rawVal : rawVal * 100;
          claims.push({
            kind: "NFC_BASIS_POINT_DELTA_CLAIM",
            metricKey: `${mm.key}_BPS`,
            metricLabel: `${mm.label} Change (bps)`,
            claimedValue: isDown ? -bpsVal : bpsVal,
            displayRoundingHalfUlp: 5,
            explicitPeriod: resolveClaimPeriod(m.index!, m.index! + snippet.length, spans, s),
            direction: isDown ? "DOWN" : "UP",
            claimText: snippet,
            sourceLocation: loc,
          });
        }
      }

      // 2. Margin / Rate % Level Claims
      for (const mm of marginMetrics) {
        const mAfter = new RegExp(`(?:${mm.re})(?:\\s+(?:of|was|were|reached|stood\\s+at|(?:expanded|contracted|improved|increased|declined|rose|fell)(?:\\s+(?:by\\s+)?\\d+(?:\\.\\d+)?\\s*(?:bps|basis\\s+points?))?\\s+to|at|is|:))\\s*(-?\\d+(?:\\.\\d+)?)\\s*%`, "gi");
        for (const m of s.matchAll(mAfter)) {
          const rawNum = m[1]!;
          const val = Number(rawNum);
          if (!Number.isFinite(val)) continue;
          const dec = rawNum.includes(".") ? rawNum.split(".")[1]!.length : 0;
          claims.push({
            kind: "NFC_MARGIN_PCT_CLAIM",
            metricKey: mm.key,
            metricLabel: mm.label,
            claimedValue: val,
            displayRoundingHalfUlp: 0.5 * Math.pow(10, -dec),
            explicitPeriod: resolveClaimPeriod(m.index!, m.index! + m[0]!.length, spans, s),
            claimText: m[0]!,
            sourceLocation: loc,
          });
        }
        const mBefore = new RegExp(`(-?\\d+(?:\\.\\d+)?)\\s*%\\s+(?:${mm.re})\\b`, "gi");
        for (const m of s.matchAll(mBefore)) {
          const rawNum = m[1]!;
          const val = Number(rawNum);
          if (!Number.isFinite(val)) continue;
          const dec = rawNum.includes(".") ? rawNum.split(".")[1]!.length : 0;
          claims.push({
            kind: "NFC_MARGIN_PCT_CLAIM",
            metricKey: mm.key,
            metricLabel: mm.label,
            claimedValue: val,
            displayRoundingHalfUlp: 0.5 * Math.pow(10, -dec),
            explicitPeriod: resolveClaimPeriod(m.index!, m.index! + m[0]!.length, spans, s),
            claimText: m[0]!,
            sourceLocation: loc,
          });
        }
      }

      // 3. YoY Growth % Claims (including "flat YoY" / "unchanged YoY" per RT116-15!)
      for (const mt of moneyMetrics) {
        if (mt.invertPositive) continue;
        const gRe = new RegExp(`(?:${mt.re})(?!\\s+(?:profit\\s+)?margin\\b)\\s+(?:grew|increased|rose|jumped|surged|up|declined|decreased|fell|dropped|down)(?:\\s+by)?\\s+(\\d+(?:\\.\\d+)?)\\s*%`, "gi");
        for (const m of s.matchAll(gRe)) {
          const snippet = m[0]!;
          const isDown = /\b(?:declined|decreased|fell|dropped|down)\b/i.test(snippet);
          const rawNum = m[1]!;
          const val = Number(rawNum);
          if (!Number.isFinite(val)) continue;
          const dec = rawNum.includes(".") ? rawNum.split(".")[1]!.length : 0;
          claims.push({
            kind: "NFC_GROWTH_YOY_CLAIM",
            metricKey: `${mt.key}_YOY`,
            metricLabel: `${mt.label} YoY Growth`,
            claimedValue: isDown ? -val : val,
            displayRoundingHalfUlp: 0.5 * Math.pow(10, -dec),
            explicitPeriod: resolveClaimPeriod(m.index!, m.index! + snippet.length, spans, s),
            direction: isDown ? "DOWN" : "UP",
            claimText: snippet,
            sourceLocation: loc,
          });
        }
        const flatRe = new RegExp(`(?:${mt.re})(?!\\s+(?:profit\\s+)?margin\\b)\\s+(?:was\\s+|remained\\s+)?(?:flat|unchanged)\\s+(?:yoy|year-over-year)\\b`, "gi");
        for (const m of s.matchAll(flatRe)) {
          claims.push({
            kind: "NFC_GROWTH_YOY_CLAIM",
            metricKey: `${mt.key}_YOY`,
            metricLabel: `${mt.label} YoY Growth`,
            claimedValue: 0,
            displayRoundingHalfUlp: 0.5,
            explicitPeriod: resolveClaimPeriod(m.index!, m.index! + m[0]!.length, spans, s),
            claimText: m[0]!,
            sourceLocation: loc,
          });
        }
      }

      // 4. Leverage & Coverage Multiple Claims (RT116-05: supports negative net leverage "-0.1x"!)
      for (const ml of multipleMetrics) {
        const multRe = new RegExp(`(?:${ml.re})(?:\\s+(?:of|was|reached|stood\\s+at|improved\\s+to|declined\\s+to|at|is|:))?\\s+(-?\\d+(?:\\.\\d+)?)\\s*[x×](?![a-z])`, "gi");
        for (const m of s.matchAll(multRe)) {
          const rawNum = m[1]!;
          const val = Number(rawNum);
          if (!Number.isFinite(val)) continue;
          const dec = rawNum.includes(".") ? rawNum.split(".")[1]!.length : 0;
          claims.push({
            kind: "NFC_MULTIPLE_RATIO_CLAIM",
            metricKey: ml.key,
            metricLabel: ml.label,
            claimedValue: val,
            displayRoundingHalfUlp: 0.5 * Math.pow(10, -dec),
            explicitPeriod: resolveClaimPeriod(m.index!, m.index! + m[0]!.length, spans, s),
            claimText: m[0]!,
            sourceLocation: loc,
          });
        }
      }

      // 5. Monetary Claims — including "from $X in FY Y to $Z in FY W" AND "up/down from $X in FY Y" (RT116-02, RT116-05, RT116-06, RT116-15)!
      for (const mt of moneyMetrics) {
        // 5a. Comparative "Revenue grew from $1.00B in FY 2024 to $1.10B in FY 2025"
        const fromToRe = new RegExp(
          `(?:${mt.re})(?!\\s+(?:profit\\s+)?margin\\b)\\s+(?:grew|increased|rose|declined|decreased|fell|moved)\\s+from\\s+${MONEY_TOKEN}(?:\\s+(?:in\\s+)?(?:FY|CY|Q[1-4])?\\s*['’]?\\d{2,4}[AEFP]?)?\\s+to\\s+${MONEY_TOKEN}`,
          "gi",
        );
        for (const m of s.matchAll(fromToRe)) {
          const full = m[0]!;
          const p1 = parseProseMoney(m[1] ?? "", m[2] ?? "", m[3]!, m[4] ?? "", m[5]!, m[6] ?? "", m[7] ?? "");
          const p2 = parseProseMoney(m[8] ?? "", m[9] ?? "", m[10]!, m[11] ?? "", m[12]!, m[13] ?? "", m[14] ?? "");
          const toOffset = full.toLowerCase().lastIndexOf(" to ");
          if (p1) {
            const val1 = mt.invertPositive && p1.value > 0 ? -p1.value : p1.value;
            const part1End = m.index! + (toOffset > 0 ? toOffset : Math.floor(full.length / 2));
            claims.push({
              kind: "NFC_MONEY_CLAIM",
              metricKey: mt.key,
              metricLabel: mt.label,
              claimedValue: val1,
              displayRoundingHalfUlp: p1.halfUlp,
              currency: p1.currency,
              explicitPeriod: resolveClaimPeriod(m.index!, part1End, spans, s),
              claimText: full.slice(0, toOffset > 0 ? toOffset : full.length).trim(),
              sourceLocation: loc,
            });
          }
          if (p2) {
            const val2 = mt.invertPositive && p2.value > 0 ? -p2.value : p2.value;
            const part2Start = m.index! + (toOffset > 0 ? toOffset + 4 : Math.floor(full.length / 2));
            claims.push({
              kind: "NFC_MONEY_CLAIM",
              metricKey: mt.key,
              metricLabel: mt.label,
              claimedValue: val2,
              displayRoundingHalfUlp: p2.halfUlp,
              currency: p2.currency,
              explicitPeriod: resolveClaimPeriod(part2Start, m.index! + full.length, spans, s),
              claimText: `${mt.label} to ${full.slice(toOffset > 0 ? toOffset + 4 : 0).trim()}`,
              sourceLocation: loc,
            });
          }
        }

        // 5b. Direct monetary claim (anchored `(?!\s+(?:profit\s+)?margin\b)` fixes RT116-02 completely!)
        const monRe = new RegExp(
          `(?:${mt.re})(?!\\s+(?:profit\\s+)?margin\\b)(?:\\s+(?:of|was|were|reached|totaled|stood\\s+at|grew(?:\\s+(?:by\\s+)?\\d+(?:\\.\\d+)?%?(?:\\s+yoy)?)?\\s+to|increased(?:\\s+(?:by\\s+)?\\d+(?:\\.\\d+)?%?(?:\\s+yoy)?)?\\s+to|declined(?:\\s+(?:by\\s+)?\\d+(?:\\.\\d+)?%?(?:\\s+yoy)?)?\\s+to|at|is|:))?\\s+${MONEY_TOKEN}`,
          "gi",
        );
        for (const m of s.matchAll(monRe)) {
          const parsed = parseProseMoney(m[1] ?? "", m[2] ?? "", m[3]!, m[4] ?? "", m[5]!, m[6] ?? "", m[7] ?? "");
          if (!parsed) continue;
          const val = mt.invertPositive && parsed.value > 0 ? -parsed.value : parsed.value;
          const claimStart = m.index!;
          const claimEnd = claimStart + m[0]!.length;
          claims.push({
            kind: "NFC_MONEY_CLAIM",
            metricKey: mt.key,
            metricLabel: mt.label,
            claimedValue: val,
            displayRoundingHalfUlp: parsed.halfUlp,
            currency: parsed.currency,
            explicitPeriod: resolveClaimPeriod(claimStart, claimEnd, spans, s),
            claimText: m[0]!,
            sourceLocation: loc,
          });
          // Also capture trailing ", up/down from $X in FY Y" comparative anchor (RT116-06)!
          const afterSlice = s.slice(claimEnd);
          const upFromRe = new RegExp(`^,?\\s+(?:up|down|compared\\s+to|vs\\.?)\\s+(?:from\\s+)?${MONEY_TOKEN}`, "i");
          const ufm = afterSlice.match(upFromRe);
          if (ufm) {
            const pPrior = parseProseMoney(ufm[1] ?? "", ufm[2] ?? "", ufm[3]!, ufm[4] ?? "", ufm[5]!, ufm[6] ?? "", ufm[7] ?? "");
            if (pPrior) {
              const pVal = mt.invertPositive && pPrior.value > 0 ? -pPrior.value : pPrior.value;
              claims.push({
                kind: "NFC_MONEY_CLAIM",
                metricKey: mt.key,
                metricLabel: mt.label,
                claimedValue: pVal,
                displayRoundingHalfUlp: pPrior.halfUlp,
                currency: pPrior.currency,
                explicitPeriod: resolveClaimPeriod(claimEnd, claimEnd + ufm[0]!.length, spans, s),
                claimText: `${mt.label} ${ufm[0]!.replace(/^,\s*/, "")}`,
                sourceLocation: loc,
              });
            }
          }
        }
      }
    }
  }

  // Deduplicate exact same (location, kind, metricKey, claimedValue, explicitPeriod) matches
  const seen = new Set<string>();
  return claims.filter((c) => {
    const sig = `${c.sourceLocation}|${c.kind}|${c.metricKey}|${c.claimedValue.toFixed(4)}|${c.explicitPeriod ?? ""}`;
    if (seen.has(sig)) return false;
    seen.add(sig);
    return true;
  });
}

function scoreToFactCheckGrade(score: number): NarrativeFactCheckMetrics["factCheckGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runNarrativeFactCheck(
  input: NarrativeFactCheckInput,
  options: NarrativeFactCheckOptions = {},
): NarrativeFactCheckReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "model.xlsx";
  const narrativeSourceName = input.narrativeSourceName ?? (input.narrativeText ? "Board Deck / Commentary" : input.pdfDoc?.fileName ?? "Narrative");
  const evaluatedAtIso = new Date().toISOString();

  const proseParts: string[] = [];
  if (input.narrativeText?.trim()) proseParts.push(input.narrativeText.trim());
  if (input.pdfDoc && input.pdfDoc.narrativeClaims.length > 0) {
    for (const nc of input.pdfDoc.narrativeClaims) {
      if (nc.contextSnippet?.trim()) proseParts.push(`[p.${nc.page}] ${nc.contextSnippet.trim()}`);
    }
  }
  const combinedText = proseParts.join("\n");

  if (!input.xlsxModel || !combinedText.trim()) {
    return {
      sourceName,
      narrativeSourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        totalClaims: 0,
        verifiedPass: 0,
        contradictionsFail: 0,
        unverifiedWatch: 0,
        currency: (options.currency || "USD").toUpperCase(),
        factCheckScore: 0,
        factCheckGrade: "N/A",
      },
      modelTruth: [],
      checks: [],
      warnings: [
        !input.xlsxModel
          ? "Upload an authoritative Excel (.xlsx/.csv) model to fact-check Board Deck / Earnings Release narrative claims."
          : "Paste Board Deck / Earnings Release commentary (or upload a narrative PDF) to run automated fact-checking.",
      ],
    };
  }

  const truth = extractWorkbookTruth(input.xlsxModel, options.currency);
  const ccy = truth.currency;
  const warnings: string[] = [...truth.warnings];
  const buckets = truth.buckets;

  if (buckets.length === 0) {
    return {
      sourceName,
      narrativeSourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        totalClaims: 0,
        verifiedPass: 0,
        contradictionsFail: 0,
        unverifiedWatch: 0,
        currency: ccy,
        factCheckScore: 0,
        factCheckGrade: "N/A",
      },
      modelTruth: [],
      checks: [],
      warnings: ["No multi-period financial statement rows detected in authoritative workbook."],
    };
  }

  const bucketByPeriod = new Map<string, PeriodTruthBucket>();
  const modelTruth: ModelTruthSnapshot[] = [];

  for (const pb of buckets) {
    bucketByPeriod.set(pb.period, pb);
    const get = (k: TruthKey) => pb.fields.get(k)?.value;
    const revenue = get("REVENUE");
    const cogs = get("COGS") !== undefined ? Math.abs(get("COGS")!) : undefined;
    const grossProfit = get("GROSS_PROFIT") ?? (revenue !== undefined && cogs !== undefined ? revenue - cogs : undefined);
    const operatingIncome = get("OP_INCOME");
    const da = get("DA") !== undefined ? Math.abs(get("DA")!) : undefined;
    const adjEbitda = get("ADJ_EBITDA") ?? (operatingIncome !== undefined && da !== undefined ? operatingIncome + da : undefined);
    const netIncome = get("NET_INCOME");
    const cfo = get("CFO");
    const capex = get("CAPEX") !== undefined ? Math.abs(get("CAPEX")!) : undefined;
    const fcf = get("FCF") ?? (cfo !== undefined && capex !== undefined ? cfo - capex : undefined);
    const cash = get("CASH");
    const totalDebt = get("TOTAL_DEBT") !== undefined ? Math.abs(get("TOTAL_DEBT")!) : undefined;
    const netDebt = get("NET_DEBT") ?? (totalDebt !== undefined && cash !== undefined ? totalDebt - cash : undefined);
    const interestExpense = get("INTEREST_EXP") !== undefined ? Math.abs(get("INTEREST_EXP")!) : undefined;
    const arr = get("ARR");

    modelTruth.push({
      period: pb.period,
      currency: ccy,
      revenue,
      grossProfit,
      operatingIncome,
      adjEbitda,
      netIncome,
      cfo,
      capex,
      fcf,
      cash,
      totalDebt,
      netDebt,
      interestExpense,
      arr,
      grossMarginPct: revenue && revenue > 0 && grossProfit !== undefined ? (grossProfit / revenue) * 100 : undefined,
      opMarginPct: revenue && revenue > 0 && operatingIncome !== undefined ? (operatingIncome / revenue) * 100 : undefined,
      ebitdaMarginPct: revenue && revenue > 0 && adjEbitda !== undefined ? (adjEbitda / revenue) * 100 : undefined,
      netMarginPct: revenue && revenue > 0 && netIncome !== undefined ? (netIncome / revenue) * 100 : undefined,
      fcfMarginPct: revenue && revenue > 0 && fcf !== undefined ? (fcf / revenue) * 100 : undefined,
      netLeverageX: adjEbitda && adjEbitda > 0 && netDebt !== undefined ? netDebt / adjEbitda : undefined,
      totalLeverageX: adjEbitda && adjEbitda > 0 && totalDebt !== undefined ? totalDebt / adjEbitda : undefined,
      interestCoverageX: interestExpense && interestExpense > 0 && (adjEbitda ?? operatingIncome) !== undefined ? (adjEbitda ?? operatingIncome)! / interestExpense : undefined,
    });
  }

  const snapByPeriod = new Map(modelTruth.map((s) => [s.period, s]));
  const histFy = buckets.filter((b) => !b.isForecast && b.seriesKey === "FY");
  const histAny = buckets.filter((b) => !b.isForecast);
  const defaultBucket = (histFy.length > 0 ? histFy[histFy.length - 1] : histAny[histAny.length - 1]) ?? buckets[buckets.length - 1]!;

  const findPriorBucket = (pb: PeriodTruthBucket): PeriodTruthBucket | undefined => {
    const stepBack = pb.seriesKey === "FY" ? 1 : pb.seriesKey === "Q" ? 4 : 2;
    return buckets.find((b) => b.seriesKey === pb.seriesKey && !b.isForecast && b.seqStep === pb.seqStep - stepBack);
  };

  const extracted = extractClaimsFromText(combinedText, narrativeSourceName);
  if (extracted.length === 0) {
    return {
      sourceName,
      narrativeSourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        totalClaims: 0,
        verifiedPass: 0,
        contradictionsFail: 0,
        unverifiedWatch: 0,
        primaryPeriod: defaultBucket.period,
        currency: ccy,
        factCheckScore: 0,
        factCheckGrade: "N/A",
      },
      modelTruth,
      checks: [],
      warnings: ["No quantitative financial claims (Revenue, EBITDA, Margins, YoY Growth, Leverage, bps) detected in narrative text."],
    };
  }

  // RT116-16: Strictly validate tolerances (reject NaN / negative values, falling back to safe defaults)!
  const validNonNeg = (v: number | undefined, def: number): number => (v !== undefined && Number.isFinite(v) && v >= 0 ? v : def);
  const moneyTolPct = validNonNeg(options.moneyTolerancePct, 0.5);
  const pctTolPp = validNonNeg(options.pctTolerancePp, 0.15);
  const bpsTol = validNonNeg(options.bpsTolerance, 10);
  const multTolX = validNonNeg(options.multipleToleranceX, 0.1);

  const checks: NarrativeFactCheckItem[] = [];
  let seq = 1;

  const getTruthValueAndRefs = (pb: PeriodTruthBucket, k: TruthKey): { value?: number; refs: NarrativeModelRef[] } => {
    const direct = pb.fields.get(k);
    if (direct) return { value: k === "CAPEX" || k === "COGS" || k === "INTEREST_EXP" || k === "TOTAL_DEBT" ? Math.abs(direct.value) : direct.value, refs: direct.sourceRefs };
    const snap = snapByPeriod.get(pb.period);
    if (k === "GROSS_PROFIT" && snap?.grossProfit !== undefined) {
      return { value: snap.grossProfit, refs: [...(pb.fields.get("REVENUE")?.sourceRefs ?? []), ...(pb.fields.get("COGS")?.sourceRefs ?? [])] };
    }
    if (k === "ADJ_EBITDA" && snap?.adjEbitda !== undefined) {
      return { value: snap.adjEbitda, refs: [...(pb.fields.get("OP_INCOME")?.sourceRefs ?? []), ...(pb.fields.get("DA")?.sourceRefs ?? [])] };
    }
    if (k === "FCF" && snap?.fcf !== undefined) {
      return { value: snap.fcf, refs: [...(pb.fields.get("CFO")?.sourceRefs ?? []), ...(pb.fields.get("CAPEX")?.sourceRefs ?? [])] };
    }
    if (k === "NET_DEBT" && snap?.netDebt !== undefined) {
      return { value: snap.netDebt, refs: [...(pb.fields.get("TOTAL_DEBT")?.sourceRefs ?? []), ...(pb.fields.get("CASH")?.sourceRefs ?? [])] };
    }
    return { value: undefined, refs: [] };
  };

  for (const cl of extracted) {
    const targetBucket = cl.explicitPeriod ? bucketByPeriod.get(cl.explicitPeriod) : defaultBucket;
    if (!targetBucket) {
      checks.push({
        id: `NFC-${seq++}`,
        kind: "NFC_UNVERIFIED_CLAIM",
        status: "WARNING",
        severity: "MEDIUM",
        sourceLocation: cl.sourceLocation,
        period: cl.explicitPeriod ?? defaultBucket.period,
        metricKey: cl.metricKey,
        metricLabel: cl.metricLabel,
        currency: cl.currency ?? ccy,
        claimText: cl.claimText,
        claimedValue: cl.claimedValue,
        unit: cl.kind === "NFC_MONEY_CLAIM" ? "MONEY" : cl.kind === "NFC_MULTIPLE_RATIO_CLAIM" ? "MULTIPLE" : cl.kind === "NFC_BASIS_POINT_DELTA_CLAIM" ? "BPS" : "PCT",
        detail: `Narrative cites period "${cl.explicitPeriod}" which is absent from the authoritative Excel model (${buckets.map((b) => b.period).join(", ")}).`,
        refs: [],
      });
      continue;
    }

    const snap = snapByPeriod.get(targetBucket.period)!;

    if (cl.kind === "NFC_MONEY_CLAIM") {
      const { value: modelVal, refs } = getTruthValueAndRefs(targetBucket, cl.metricKey as TruthKey);
      if (modelVal === undefined) {
        checks.push({
          id: `NFC-${seq++}`,
          kind: "NFC_UNVERIFIED_CLAIM",
          status: "WARNING",
          severity: "MEDIUM",
          sourceLocation: cl.sourceLocation,
          period: targetBucket.period,
          metricKey: cl.metricKey,
          metricLabel: cl.metricLabel,
          currency: cl.currency ?? ccy,
          claimText: cl.claimText,
          claimedValue: cl.claimedValue,
          unit: "MONEY",
          detail: `Narrative claims ${cl.metricLabel} of ${formatFactCheckMoney(cl.claimedValue, cl.currency ?? ccy)}, but no matching row was found in ${targetBucket.period}.`,
          refs: [],
        });
        continue;
      }
      // RT116-17: Set variance: undefined on currency conflicts (never subtract EUR - USD)!
      if (cl.currency && cl.currency !== ccy) {
        checks.push({
          id: `NFC-${seq++}`,
          kind: "NFC_MONEY_CLAIM",
          status: "FAIL",
          severity: "CRITICAL",
          sourceLocation: cl.sourceLocation,
          period: targetBucket.period,
          metricKey: cl.metricKey,
          metricLabel: cl.metricLabel,
          currency: ccy,
          claimText: cl.claimText,
          claimedValue: cl.claimedValue,
          modelValue: modelVal,
          variance: undefined,
          unit: "MONEY",
          detail: `Currency conflict: narrative states ${cl.currency} (${cl.claimText}) while authoritative workbook reports ${ccy} (${formatFactCheckMoney(modelVal, ccy)}).`,
          refs,
        });
        continue;
      }
      const variance = cl.claimedValue - modelVal;
      const absTol = Math.max(cl.displayRoundingHalfUlp, Math.abs(modelVal) * (moneyTolPct / 100));
      const ok = Math.abs(variance) <= absTol;
      checks.push({
        id: `NFC-${seq++}`,
        kind: "NFC_MONEY_CLAIM",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "CRITICAL",
        sourceLocation: cl.sourceLocation,
        period: targetBucket.period,
        metricKey: cl.metricKey,
        metricLabel: cl.metricLabel,
        currency: ccy,
        claimText: cl.claimText,
        claimedValue: cl.claimedValue,
        modelValue: modelVal,
        variance,
        unit: "MONEY",
        detail: `Narrative "${cl.claimText}" (${formatFactCheckMoney(cl.claimedValue, ccy)}) vs Authoritative Model ${targetBucket.period} ${formatFactCheckMoney(modelVal, ccy)} (var ${formatFactCheckMoney(variance, ccy)}; display rounding tol ±${formatFactCheckMoney(absTol, ccy)}).`,
        refs,
      });
    } else if (cl.kind === "NFC_MARGIN_PCT_CLAIM") {
      let modelVal: number | undefined;
      let refs: NarrativeModelRef[] = [];
      const revR = getTruthValueAndRefs(targetBucket, "REVENUE");
      if (cl.metricKey === "GROSS_MARGIN") {
        modelVal = snap.grossMarginPct;
        refs = [...getTruthValueAndRefs(targetBucket, "GROSS_PROFIT").refs, ...revR.refs];
      } else if (cl.metricKey === "OP_MARGIN") {
        modelVal = snap.opMarginPct;
        refs = [...getTruthValueAndRefs(targetBucket, "OP_INCOME").refs, ...revR.refs];
      } else if (cl.metricKey === "EBITDA_MARGIN") {
        modelVal = snap.ebitdaMarginPct;
        refs = [...getTruthValueAndRefs(targetBucket, "ADJ_EBITDA").refs, ...revR.refs];
      } else if (cl.metricKey === "NET_MARGIN") {
        modelVal = snap.netMarginPct;
        refs = [...getTruthValueAndRefs(targetBucket, "NET_INCOME").refs, ...revR.refs];
      } else if (cl.metricKey === "FCF_MARGIN") {
        modelVal = snap.fcfMarginPct;
        refs = [...getTruthValueAndRefs(targetBucket, "FCF").refs, ...revR.refs];
      } else if (cl.metricKey === "EFFECTIVE_TAX_RATE") {
        const pt = getTruthValueAndRefs(targetBucket, "PRETAX_INCOME");
        const tx = getTruthValueAndRefs(targetBucket, "INCOME_TAX");
        if (pt.value && pt.value > 0 && tx.value !== undefined) {
          modelVal = (Math.abs(tx.value) / pt.value) * 100;
          refs = [...tx.refs, ...pt.refs];
        }
      }
      if (modelVal === undefined) {
        checks.push({
          id: `NFC-${seq++}`,
          kind: "NFC_UNVERIFIED_CLAIM",
          status: "WARNING",
          severity: "MEDIUM",
          sourceLocation: cl.sourceLocation,
          period: targetBucket.period,
          metricKey: cl.metricKey,
          metricLabel: cl.metricLabel,
          currency: ccy,
          claimText: cl.claimText,
          claimedValue: cl.claimedValue,
          unit: "PCT",
          detail: `Cannot recompute ${cl.metricLabel} in ${targetBucket.period} — numerator or denominator missing from workbook.`,
          refs: [],
        });
        continue;
      }
      const variance = cl.claimedValue - modelVal;
      const tol = Math.max(cl.displayRoundingHalfUlp, pctTolPp);
      const ok = Math.abs(variance) <= tol;
      checks.push({
        id: `NFC-${seq++}`,
        kind: "NFC_MARGIN_PCT_CLAIM",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sourceLocation: cl.sourceLocation,
        period: targetBucket.period,
        metricKey: cl.metricKey,
        metricLabel: cl.metricLabel,
        currency: ccy,
        claimText: cl.claimText,
        claimedValue: cl.claimedValue,
        modelValue: modelVal,
        variance,
        unit: "PCT",
        detail: `Narrative "${cl.claimText}" (${cl.claimedValue.toFixed(2)}%) vs Model ${targetBucket.period} ${modelVal.toFixed(2)}% (var ${variance >= 0 ? "+" : ""}${variance.toFixed(2)} pp).`,
        refs,
      });
    } else if (cl.kind === "NFC_GROWTH_YOY_CLAIM") {
      const baseKey = cl.metricKey.replace(/_YOY$/, "") as TruthKey;
      const priorBucket = findPriorBucket(targetBucket);
      const currR = getTruthValueAndRefs(targetBucket, baseKey);
      const prevR = priorBucket ? getTruthValueAndRefs(priorBucket, baseKey) : { value: undefined, refs: [] };
      if (!priorBucket || currR.value === undefined || prevR.value === undefined || Math.abs(prevR.value) <= 0) {
        checks.push({
          id: `NFC-${seq++}`,
          kind: "NFC_UNVERIFIED_CLAIM",
          status: "WARNING",
          severity: "MEDIUM",
          sourceLocation: cl.sourceLocation,
          period: targetBucket.period,
          metricKey: cl.metricKey,
          metricLabel: cl.metricLabel,
          currency: ccy,
          claimText: cl.claimText,
          claimedValue: cl.claimedValue,
          unit: "PCT",
          detail: `Cannot verify YoY growth for ${cl.metricLabel} in ${targetBucket.period} — prior-year baseline missing or zero.`,
          refs: currR.refs,
        });
        continue;
      }
      const modelGrowth = ((currR.value - prevR.value) / Math.abs(prevR.value)) * 100;
      const variance = cl.claimedValue - modelGrowth;
      const tol = Math.max(cl.displayRoundingHalfUlp, pctTolPp);
      const directionMismatch = (cl.direction === "UP" && modelGrowth < -tol) || (cl.direction === "DOWN" && modelGrowth > tol);
      const ok = !directionMismatch && Math.abs(variance) <= tol;
      checks.push({
        id: `NFC-${seq++}`,
        kind: "NFC_GROWTH_YOY_CLAIM",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : directionMismatch ? "CRITICAL" : "HIGH",
        sourceLocation: cl.sourceLocation,
        period: `${priorBucket.period} → ${targetBucket.period}`,
        metricKey: cl.metricKey,
        metricLabel: cl.metricLabel,
        currency: ccy,
        claimText: cl.claimText,
        claimedValue: cl.claimedValue,
        modelValue: modelGrowth,
        variance,
        unit: "PCT",
        detail: `${directionMismatch ? "DIRECTION REVERSAL: " : ""}Narrative "${cl.claimText}" (${cl.claimedValue >= 0 ? "+" : ""}${cl.claimedValue.toFixed(2)}%) vs Model ${priorBucket.period}→${targetBucket.period} ${modelGrowth >= 0 ? "+" : ""}${modelGrowth.toFixed(2)}% (var ${variance >= 0 ? "+" : ""}${variance.toFixed(2)} pp).`,
        refs: [...prevR.refs, ...currR.refs],
      });
    } else if (cl.kind === "NFC_MULTIPLE_RATIO_CLAIM") {
      let modelVal: number | undefined;
      let refs: NarrativeModelRef[] = [];
      const ebitdaR = getTruthValueAndRefs(targetBucket, "ADJ_EBITDA");
      if (cl.metricKey === "NET_LEVERAGE") {
        modelVal = snap.netLeverageX;
        refs = [...getTruthValueAndRefs(targetBucket, "NET_DEBT").refs, ...ebitdaR.refs];
      } else if (cl.metricKey === "TOTAL_LEVERAGE") {
        modelVal = snap.totalLeverageX;
        refs = [...getTruthValueAndRefs(targetBucket, "TOTAL_DEBT").refs, ...ebitdaR.refs];
      } else if (cl.metricKey === "INTEREST_COVERAGE") {
        modelVal = snap.interestCoverageX;
        refs = [...ebitdaR.refs, ...getTruthValueAndRefs(targetBucket, "INTEREST_EXP").refs];
      }
      if (modelVal === undefined) {
        checks.push({
          id: `NFC-${seq++}`,
          kind: "NFC_UNVERIFIED_CLAIM",
          status: "WARNING",
          severity: "MEDIUM",
          sourceLocation: cl.sourceLocation,
          period: targetBucket.period,
          metricKey: cl.metricKey,
          metricLabel: cl.metricLabel,
          currency: ccy,
          claimText: cl.claimText,
          claimedValue: cl.claimedValue,
          unit: "MULTIPLE",
          detail: `Cannot recompute ${cl.metricLabel} in ${targetBucket.period} — required debt/EBITDA/interest rows missing.`,
          refs: [],
        });
        continue;
      }
      const variance = cl.claimedValue - modelVal;
      const tol = Math.max(cl.displayRoundingHalfUlp, multTolX);
      const ok = Math.abs(variance) <= tol;
      checks.push({
        id: `NFC-${seq++}`,
        kind: "NFC_MULTIPLE_RATIO_CLAIM",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sourceLocation: cl.sourceLocation,
        period: targetBucket.period,
        metricKey: cl.metricKey,
        metricLabel: cl.metricLabel,
        currency: ccy,
        claimText: cl.claimText,
        claimedValue: cl.claimedValue,
        modelValue: modelVal,
        variance,
        unit: "MULTIPLE",
        detail: `Narrative "${cl.claimText}" (${cl.claimedValue.toFixed(2)}×) vs Model ${targetBucket.period} ${modelVal.toFixed(2)}× (var ${variance >= 0 ? "+" : ""}${variance.toFixed(2)}×).`,
        refs,
      });
    } else if (cl.kind === "NFC_BASIS_POINT_DELTA_CLAIM") {
      const baseMgn = cl.metricKey.replace(/_BPS$/, "");
      const priorBucket = findPriorBucket(targetBucket);
      const prevSnap = priorBucket ? snapByPeriod.get(priorBucket.period) : undefined;
      const pickMgn = (s: ModelTruthSnapshot | undefined) =>
        baseMgn === "GROSS_MARGIN"
          ? s?.grossMarginPct
          : baseMgn === "EBITDA_MARGIN"
            ? s?.ebitdaMarginPct
            : baseMgn === "OP_MARGIN"
              ? s?.opMarginPct
              : baseMgn === "NET_MARGIN"
                ? s?.netMarginPct
                : baseMgn === "FCF_MARGIN"
                  ? s?.fcfMarginPct
                  : undefined;
      const currM = pickMgn(snap);
      const prevM = pickMgn(prevSnap);
      if (!priorBucket || currM === undefined || prevM === undefined) {
        checks.push({
          id: `NFC-${seq++}`,
          kind: "NFC_UNVERIFIED_CLAIM",
          status: "WARNING",
          severity: "MEDIUM",
          sourceLocation: cl.sourceLocation,
          period: targetBucket.period,
          metricKey: cl.metricKey,
          metricLabel: cl.metricLabel,
          currency: ccy,
          claimText: cl.claimText,
          claimedValue: cl.claimedValue,
          unit: "BPS",
          detail: `Cannot verify ${cl.metricLabel} — prior or current margin missing in workbook.`,
          refs: [],
        });
        continue;
      }
      const modelBps = (currM - prevM) * 100;
      const variance = cl.claimedValue - modelBps;
      const directionMismatch = (cl.direction === "UP" && modelBps < -bpsTol) || (cl.direction === "DOWN" && modelBps > bpsTol);
      const ok = !directionMismatch && Math.abs(variance) <= bpsTol;
      checks.push({
        id: `NFC-${seq++}`,
        kind: "NFC_BASIS_POINT_DELTA_CLAIM",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : directionMismatch ? "CRITICAL" : "HIGH",
        sourceLocation: cl.sourceLocation,
        period: `${priorBucket.period} → ${targetBucket.period}`,
        metricKey: cl.metricKey,
        metricLabel: cl.metricLabel,
        currency: ccy,
        claimText: cl.claimText,
        claimedValue: cl.claimedValue,
        modelValue: modelBps,
        variance,
        unit: "BPS",
        detail: `${directionMismatch ? "DIRECTION REVERSAL: " : ""}Narrative "${cl.claimText}" (${cl.claimedValue >= 0 ? "+" : ""}${cl.claimedValue.toFixed(0)} bps) vs Model ${modelBps >= 0 ? "+" : ""}${modelBps.toFixed(0)} bps (${prevM.toFixed(2)}% → ${currM.toFixed(2)}%).`,
        refs: [...(priorBucket.fields.get("REVENUE")?.sourceRefs ?? []), ...(targetBucket.fields.get("REVENUE")?.sourceRefs ?? [])],
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: NarrativeFactCheckReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const score = checks.length === 0 ? 0 : Math.max(0, Math.round(((passCount + warningCount * 0.5) / checks.length) * 100 - failCount * 10));

  return {
    sourceName,
    narrativeSourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      totalClaims: checks.length,
      verifiedPass: passCount,
      contradictionsFail: failCount,
      unverifiedWatch: warningCount,
      primaryPeriod: defaultBucket.period,
      currency: ccy,
      factCheckScore: score,
      factCheckGrade: checks.length === 0 ? "N/A" : scoreToFactCheckGrade(score),
    },
    modelTruth,
    checks,
    warnings,
  };
}

export function renderNarrativeFactCheckMarkdown(
  report: NarrativeFactCheckReport,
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
  // RT116-20: Explicit pp / signed variance formatting!
  const fmt = (v: number | undefined, u: NarrativeFactCheckItem["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(2)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "BPS") return `${v >= 0 ? "+" : ""}${v.toFixed(0)} bps`;
    return `${sgn}${formatFactCheckMoney(v, c)}`;
  };

  const lines: string[] = [
    "# Crossfoot Board Deck & Earnings Release Narrative Fact-Check Memo",
    "",
    `- **Authoritative Model:** ${escMd(engagement?.clientName || report.sourceName)} (${escMd(m.primaryPeriod ?? "Latest")} · ${safeCcy})`,
    `- **Narrative Document:** ${escMd(report.narrativeSourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period / Scope:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **Fact-Check Integrity Score:** **${m.factCheckScore}/100 (Grade ${m.factCheckGrade})** — **${report.overallStatus}** (${m.verifiedPass} Verified · ${m.contradictionsFail} Contradictions · ${m.unverifiedWatch} Unsubstantiated out of ${m.totalClaims} claims)`,
    "",
    "## Narrative-to-Model Claim Verification Register",
    "| ID | Source | Period | Metric | Narrative Claim | Model Truth | Variance | Status |",
    "| --- | --- | --- | --- | ---: | ---: | ---: | :---: |",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.sourceLocation)} | ${escMd(c.period)} | ${escMd(c.metricLabel)} | ${escMd(fmt(c.claimedValue, c.unit, c.currency || safeCcy, false))} | ${escMd(fmt(c.modelValue, c.unit, c.currency || safeCcy, false))} | ${escMd(fmt(c.variance, c.unit, c.currency || safeCcy, true))} | **${c.status}** |`,
    );
  }
  return lines.join("\n");
}
