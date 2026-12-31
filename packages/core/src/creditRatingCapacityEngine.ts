/**
 * Crossfoot v13.1.0 — 1,440 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #9: Institutional Credit Rating, Debt Capacity,
 * Maintenance Covenant Headroom & Maturity Wall Stress Matrix Audit Engine
 *
 * Hardened across ALL 35 Round 121 Independent Staff Red-Team findings (`RT121-01` .. `RT121-35`):
 *  1. CREDIT_LEVERAGE_AND_COVERAGE   — Independent verification of Gross/Net/1L-Gross/1L-Net Leverage, Interest Coverage, FCCR, FCF/Debt & Capital Structure Sanity
 *  2. CREDIT_COVENANT_HEADROOM       — Dual Gross/Net/1L Leverage, Interest Coverage, FCCR & Liquidity Covenant Breach + <15% Tight Cushion Watch (incl. negative-EBITDA breach!)
 *  3. CREDIT_MATURITY_WALL           — Annual Debt Maturity Schedule Footing === Total Debt & Total Maturities + Near-Term (>35%) & Single-Year (>45%) Refi Cliff Watches
 *  4. CREDIT_SYNTHETIC_RATING        — Institutional S&P/Moody's Synthetic Credit Rating Tier (AA..CCC) & Incremental Debt Capacity Proof
 *  5. CREDIT_DOWNSIDE_STRESS         — Simultaneous -EBITDA & +SOFR Rate Shock Stress Screen across Net, Gross, 1L Leverage, Int Cov & FCCR Covenants
 *  6. CREDIT_EVAL_ERROR              — Pre-filter full scan across ALL rows/columns (including headers & maturity tables) for formula errors & STALE_CACHE
 *  + Full Native PDF Table Extractor (`parseCreditRatingPdf`) with LTM-column selection, covenants & maturity wall parity!
 */

import { KNOWN_FX_CURRENCIES } from "./fx.ts";
import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type CreditCheckKind =
  | "CREDIT_LEVERAGE_AND_COVERAGE"
  | "CREDIT_COVENANT_HEADROOM"
  | "CREDIT_MATURITY_WALL"
  | "CREDIT_SYNTHETIC_RATING"
  | "CREDIT_DOWNSIDE_STRESS"
  | "CREDIT_EVAL_ERROR";

export interface CreditAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface CreditAuditCheck {
  id: string;
  kind: CreditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sheetName: string;
  category: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "RATING";
  currency: string;
  refs: CreditAuditRef[];
}

export interface CreditMaturityBucket {
  yearLabel: string;
  yearNum?: number;
  amount: number;
  sharePct: number;
  ref?: CreditAuditRef;
}

export interface CreditCovenantItem {
  name: string;
  kind: "MAX_LEVERAGE" | "MIN_COVERAGE" | "MIN_LIQUIDITY";
  actual: number;
  threshold: number;
  ebitdaCushionPct?: number;
  headroomAmount?: number;
  status: "PASS" | "WARNING" | "FAIL";
  refs: CreditAuditRef[];
}

export interface CreditRatingMetrics {
  currency: string;
  ltmEbitda?: number;
  totalDebt?: number;
  firstLienDebt?: number;
  cash?: number;
  netDebt?: number;
  interestExpense?: number;
  capex?: number;
  grossLeverageX?: number;
  netLeverageX?: number;
  firstLienLeverageX?: number;
  firstLienNetLeverageX?: number;
  interestCoverageX?: number;
  fccrX?: number;
  fcfToDebtPct?: number;
  syntheticRating: "AA" | "A" | "BBB" | "BB" | "B" | "CCC" | "N/A";
  incrementalDebtCapacity?: number;
  nearTermMaturityPct?: number;
  peakSingleYearMaturityPct?: number;
  ebitdaShockPct: number;
  rateShockBps: number;
  stressedNetLeverageX?: number;
  stressedGrossLeverageX?: number;
  stressedInterestCoverageX?: number;
  creditScore: number; // 0..100
  creditGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CreditRatingCapacityReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CreditRatingMetrics;
  covenants: CreditCovenantItem[];
  maturities: CreditMaturityBucket[];
  checks: CreditAuditCheck[];
  warnings: string[];
}

export interface CreditRatingAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface CreditRatingAuditOptions {
  currency?: string;
  materiality?: number;
  maxLeverageCovenant?: number;
  minCoverageCovenant?: number;
  ebitdaShockPct?: number; // default 20 (%)
  rateShockBps?: number; // default 200 (bps)
}

type CreditMetricKey =
  | "LTM_EBITDA"
  | "TOTAL_DEBT"
  | "FIRST_LIEN_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "INTEREST_EXPENSE"
  | "CAPEX"
  | "CASH_TAXES"
  | "MANDATORY_AMORT"
  | "TOTAL_LIQUIDITY"
  | "GROSS_LEVERAGE"
  | "NET_LEVERAGE"
  | "FIRST_LIEN_LEVERAGE"
  | "FIRST_LIEN_NET_LEVERAGE"
  | "INTEREST_COVERAGE"
  | "FCCR"
  | "FCF_TO_DEBT"
  | "MAX_LEV_COV"
  | "MAX_NET_LEV_COV"
  | "MAX_1L_LEV_COV"
  | "MAX_1L_NET_LEV_COV"
  | "MIN_INT_COV"
  | "MIN_FCCR_COV"
  | "MIN_LIQ_COV"
  | "FLOATING_DEBT_PCT";

const CREDIT_MONEY_KEYS = new Set<CreditMetricKey>([
  "LTM_EBITDA",
  "TOTAL_DEBT",
  "FIRST_LIEN_DEBT",
  "CASH",
  "NET_DEBT",
  "INTEREST_EXPENSE",
  "CAPEX",
  "CASH_TAXES",
  "MANDATORY_AMORT",
  "TOTAL_LIQUIDITY",
  "MIN_LIQ_COV",
]);

const CREDIT_PCT_KEYS = new Set<CreditMetricKey>(["FCF_TO_DEBT", "FLOATING_DEBT_PCT"]);

function ccySym(ccy: string): string {
  const c = (ccy || "USD").toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY") return "¥";
  if (c === "KRW") return "₩";
  if (c === "INR") return "₹";
  if (c === "CAD") return "C$";
  if (c === "AUD") return "A$";
  if (c === "SGD") return "S$";
  if (c === "HKD") return "HK$";
  return `${c} `;
}

export function formatCreditMoney(val: number, ccy = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = ccySym(ccy);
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
  if (/\bs\$|\bsgd\b/i.test(text)) return "SGD";
  if (/\bhk\$|\bhkd\b/i.test(text)) return "HKD";
  if (/\beur\b|€/i.test(text)) return "EUR";
  if (/\bgbp\b|£/i.test(text)) return "GBP";
  if (/\bchf\b/i.test(text)) return "CHF";
  if (/\binr\b|₹/i.test(text)) return "INR";
  if (/\bkrw\b|₩/i.test(text)) return "KRW";
  if (/\bjpy\b|¥/i.test(text)) return "JPY";
  for (const iso of KNOWN_FX_CURRENCIES) {
    if (new RegExp(`\\b${iso}\\b`, "i").test(text)) return iso;
  }
  if (/(?:^|[\s(+-])\$(?=\s*(?:in\b|millions?|billions?|thousands?|mm\b|mn\b|bn\b|\d))/i.test(text)) return "USD";
  return undefined;
}

function detectScale(text: string): number | undefined {
  const ccyPat = "(?:[$€£¥₹₩]|us\\$|c\\$|a\\$|s\\$|hk\\$|usd|eur|gbp|cad|aud|chf|jpy|krw|inr|sgd)";
  const matchUnit = (cl: string): number | undefined => {
    if (new RegExp(`\\b(?:billions?|bn)\\b|${ccyPat}\\s*b\\b(?!\\s*[&\\-])`, "i").test(cl)) return 1e9;
    if (new RegExp(`\\b(?:millions?|mm|mn)\\b|${ccyPat}\\s*m\\b(?!\\s*[&\\-])`, "i").test(cl)) return 1e6;
    if (new RegExp(`\\b(?:thousands?|000s?)\\b|${ccyPat}\\s*k\\b(?!\\s*[&\\-\\d])`, "i").test(cl)) return 1e3;
    return undefined;
  };
  const parenClauses = [...text.matchAll(/\(([^)]+)\)/g)].map((m) => m[1] ?? "");
  for (const rawCl of parenClauses) {
    for (const part of rawCl.split(/[;,]/)) {
      const cl = part.replace(/\b(?:except\s+)?[^;,)]*\bper\s+share\b[^;,)]*/gi, "").trim();
      if (!cl) continue;
      const u = matchUnit(cl);
      if (u) return u;
    }
  }
  const cleaned = text.replace(/\b(?:except\s+)?[^;,)\n]*\bper\s+share\b[^;,)\n]*/gi, "");
  if (new RegExp(`\\bin\\s+${ccyPat}?\\s*(?:billions?|bn)\\b`, "i").test(cleaned)) return 1e9;
  if (new RegExp(`\\bin\\s+${ccyPat}?\\s*(?:millions?|mm|mn)\\b`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\bin\\s+${ccyPat}?\\s*(?:thousands?|000s?)\\b`, "i").test(cleaned)) return 1e3;
  return undefined;
}

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

/** RT121-03 + RT121-10: Split 1L Net vs Gross Leverage and exclude secondary/covenant/subordinated/growth rows from core inputs! */
function classifyCreditRowLabel(rawLabel: string): CreditMetricKey | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 105) return null;

  // Covenant thresholds FIRST!
  if (/\b(?:max(?:imum)?|covenant)\s+(?:first[\s-]*lien|1l|senior\s+secured)\s+net\s+leverage\b|\b(?:first[\s-]*lien|1l)\s+net\s+leverage\s+(?:covenant|max(?:imum)?)\b/i.test(low)) {
    return "MAX_1L_NET_LEV_COV";
  }
  if (/\b(?:max(?:imum)?|covenant)\s+(?:first[\s-]*lien|1l|senior\s+secured)\s+(?:gross\s+)?leverage\b|\b(?:first[\s-]*lien|1l)\s+leverage\s+(?:covenant|max(?:imum)?)\b/i.test(low)) {
    return "MAX_1L_LEV_COV";
  }
  if (/\b(?:max(?:imum)?|covenant)\s+(?:total\s+)?net\s+leverage\b|\bnet\s+leverage\s+(?:covenant|max(?:imum)?)\b/i.test(low)) {
    return "MAX_NET_LEV_COV";
  }
  if (/\b(?:max(?:imum)?|covenant)\s+(?:total\s+|gross\s+)?leverage\b|\b(?:total\s+)?leverage\s+(?:covenant|max(?:imum)?)\b/i.test(low)) {
    return "MAX_LEV_COV";
  }
  if (/\b(?:min(?:imum)?|covenant)\s+(?:fixed\s+charge|fccr)\b|\bfccr\s+(?:covenant|min(?:imum)?)\b/i.test(low)) {
    return "MIN_FCCR_COV";
  }
  if (/\b(?:min(?:imum)?|covenant)\s+interest\s+coverage\b|\binterest\s+coverage\s+(?:covenant|min(?:imum)?)\b/i.test(low)) {
    return "MIN_INT_COV";
  }
  if (/\b(?:min(?:imum)?|covenant)\s+liquidity\b|\bliquidity\s+(?:covenant|min(?:imum)?)\b/i.test(low)) {
    return "MIN_LIQ_COV";
  }

  // Ratios!
  if (/\b(?:first[\s-]*lien|1l|senior\s+secured)\s+net\s+leverage\b|\b(?:1l|first[\s-]*lien)\s+net\s+debt\s*\/\s*ebitda\b/i.test(low)) {
    return "FIRST_LIEN_NET_LEVERAGE";
  }
  if (/\b(?:first[\s-]*lien|1l|senior\s+secured)\s+(?:gross\s+)?leverage\b|\b(?:1l|first[\s-]*lien)\s+debt\s*\/\s*ebitda\b/i.test(low)) {
    return "FIRST_LIEN_LEVERAGE";
  }
  if (/\b(?:total\s+)?net\s+leverage\b|\bnet\s+debt\s*\/\s*ebitda\b/i.test(low)) return "NET_LEVERAGE";
  if (/\b(?:total\s+|gross\s+)?leverage(?:\s+ratio)?\b|\b(?:total\s+)?debt\s*\/\s*ebitda\b/i.test(low)) return "GROSS_LEVERAGE";
  if (/\bfixed\s+charge\s+coverage(?:\s+ratio)?\b|\bfccr\b/i.test(low)) return "FCCR";
  if (/\b(?:cash\s+)?interest\s+coverage(?:\s+ratio)?\b|\bebitda\s*\/\s*(?:cash\s+)?interest\b/i.test(low)) return "INTEREST_COVERAGE";
  if (/\bfcf\s*\/\s*(?:total\s+)?debt\b|\bfree\s+cash\s+flow\s+to\s+debt\b/i.test(low)) return "FCF_TO_DEBT";
  if (/\bfloating[\s-]*rate\s+(?:debt\s+)?%|%\s+floating[\s-]*rate\b/i.test(low)) return "FLOATING_DEBT_PCT";

  // RT121-03: Exclude covenant/subordinate/growth/stressed/prior/target qualifiers on core dollar inputs!
  const isSecondaryQualifier = /\b(?:min(?:imum)?|max(?:imum)?|covenant|subordinated|mezzanine|second[\s-]*lien|2l|unsecured|growth|implied|target|stressed|prior|beginning|ending|pro\s+forma\s+add)\b/i.test(low);
  if (/\b(?:ltm|adjusted|adj\.?|consolidated)?\s*ebitda\b/i.test(low) && !isSecondaryQualifier && !/\bmargin|%|\/|mult|growth|shock|stress|cushion|headroom/i.test(low)) {
    return "LTM_EBITDA";
  }
  if (/\b(?:first[\s-]*lien|1l|senior\s+secured)\s+debt\b/i.test(low) && !/\/|%|leverage|covenant/i.test(low)) return "FIRST_LIEN_DEBT";
  if (/\b(?:total\s+|consolidated\s+)?net\s+debt\b/i.test(low) && !isSecondaryQualifier && !/\/|%|leverage/i.test(low)) return "NET_DEBT";
  if (/\b(?:total\s+|gross\s+|consolidated\s+)?debt\b/i.test(low) && !isSecondaryQualifier && !/\bnet\s+debt|first[\s-]*lien|1l|senior\s+secured|\/|%|leverage|service|capacity|matur|floating|fixed/i.test(low)) {
    return "TOTAL_DEBT";
  }
  if (/\b(?:unrestricted\s+)?cash(?:\s+(?:&|and)\s+(?:equivalents|marketable\s+securities))?\b/i.test(low) && !isSecondaryQualifier && !/\btax|interest|flow|sweep|burn|conversion|fcf/i.test(low)) {
    return "CASH";
  }
  if (/\b(?:cash\s+)?interest\s+expense\b|\bannual\s+interest\b/i.test(low) && !isSecondaryQualifier && !/\bcoverage|\/|%/i.test(low)) return "INTEREST_EXPENSE";
  if (/\b(?:maintenance\s+|total\s+)?capex\b|\bcapital\s+expenditures?\b/i.test(low) && !isSecondaryQualifier && !/%|\//i.test(low)) return "CAPEX";
  if (/\bcash\s+taxes?\b/i.test(low) && !isSecondaryQualifier && !/%|\//i.test(low)) return "CASH_TAXES";
  if (/\bmandatory\s+(?:debt\s+)?amort(?:ization)?\b|\bscheduled\s+amort(?:ization)?\b/i.test(low)) return "MANDATORY_AMORT";
  if (/\btotal\s+liquidity\b|\bavailable\s+liquidity\b/i.test(low) && !/\bmin(?:imum)?|covenant/i.test(low)) return "TOTAL_LIQUIDITY";

  return null;
}

function parseCreditNumber(
  raw: string,
  kind: "MONEY" | "MULTIPLE" | "PCT",
): { value: number; hasInlineMult: boolean; isPct: boolean } | null {
  const s0 = raw.trim();
  if (!s0 || /^[-—–]+$|^n\/?a$|^n\.?m\.?$|^none$/i.test(s0) || isErrorToken(s0)) return null;
  const isPct = s0.endsWith("%");
  const hasX = /[x×]\s*$/i.test(s0);
  if (kind === "MONEY" && (isPct || hasX)) return null;
  let s = s0;
  if (kind === "PCT" && isPct) s = s.replace(/%$/, "").trim();
  else if (kind === "MULTIPLE" && hasX) s = s.replace(/[x×]\s*$/i, "").trim();
  const ccyRe = /^(?:US\$|C\$|A\$|S\$|HK\$|CHF|EUR|GBP|JPY|INR|KRW|CAD|AUD|SGD|USD|[$€£¥₹₩])\s*/i;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) { neg = true; s = s.slice(1, -1).trim(); }
  s = s.replace(ccyRe, "");
  if (s.startsWith("-")) { neg = !neg; s = s.slice(1).trim(); }
  else if (s.startsWith("+")) s = s.slice(1).trim();
  s = s.replace(ccyRe, "");
  let mult = 1;
  let hasInlineMult = false;
  if (kind === "MONEY") {
    const mMatch = s.match(/^([0-9.,\s]+)\s*(bn|b|mm|mn|m|k)\b$/i);
    if (mMatch) {
      s = mMatch[1]!.trim();
      const u = mMatch[2]!.toLowerCase();
      hasInlineMult = true;
      if (u === "b" || u === "bn") mult = 1e9;
      else if (u === "m" || u === "mm" || u === "mn") mult = 1e6;
      else if (u === "k") mult = 1e3;
    }
  }
  s = s.replace(/\s+/g, "").replace(/,/g, "");
  if (!/^[0-9.]+$/.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  return { value: (neg ? -1 : 1) * num * mult, hasInlineMult, isPct };
}

function isCovenantHeaderText(txt: string): boolean {
  const low = txt.trim().toLowerCase();
  if (!low || /\b(?:historical|prior|peak|trough|case|scenario|actual|ltm|ttm|fy\d)\b/i.test(low)) return false;
  return /\b(?:covenant|limit|threshold|max(?:imum)?\s*(?:cov|lev|limit)|min(?:imum)?\s*(?:cov|liq|limit)|covenant\s+(?:max|min|limit))\b/i.test(low);
}

interface MetricEntry {
  value: number;
  label: string;
  ref: CreditAuditRef;
}

interface RawMaturityEntry {
  yearLabel: string;
  yearNum?: number;
  amount: number;
  ref: CreditAuditRef;
}

interface ParsedCreditData {
  sheetName: string;
  currency: string;
  moneyScale: number;
  metrics: Partial<Record<CreditMetricKey, MetricEntry>>;
  maturities: RawMaturityEntry[];
  negativeMaturities: RawMaturityEntry[];
  maturityTotal?: MetricEntry;
  formulaErrors: Array<{ category: string; colLabel: string; raw: string; ref: CreditAuditRef }>;
  warnings: string[];
}

function parseCreditRatingWorkbook(wb: XlsxWorkbookModel, overrideCcy?: string): ParsedCreditData | null {
  interface CellSnap {
    raw: string;
    num?: number;
    inlineSuffixScaled: boolean;
    isPctFmt: boolean;
    addr: string;
    err: boolean;
    errRaw?: string;
    staleCache: boolean;
  }

  const candidates: Array<{ data: ParsedCreditData; score: number }> = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<number, Map<number, CellSnap>>();
    let maxRow = 0;
    let maxCol = 0;
    const topTexts: string[] = [sheet.name.replace(/[_-]+/g, " ")];

    for (const [addr, cell] of sheet.cells.entries()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      const isErr = cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR";
      // RT121-30: Tighten /0 regex so /0.5 is never misclassified as #DIV/0!
      const errTok =
        typeof cell.evaluatedValue === "string" && isErrorToken(cell.evaluatedValue)
          ? cell.evaluatedValue.trim()
          : typeof cell.cachedValue === "string" && isErrorToken(cell.cachedValue)
            ? cell.cachedValue.trim()
            : cell.formula && /\/\s*0(?:\.0+)?(?=$|[^0-9.])/.test(cell.formula)
              ? "#DIV/0!"
              : undefined;
      const rv = isErr ? undefined : (cell.evaluatedValue ?? cell.cachedValue);
      const isNonFinite = typeof rv === "number" && !Number.isFinite(rv);
      const raw = rv === null || rv === undefined ? "" : String(rv);
      if (!grid.has(cell.row)) grid.set(cell.row, new Map());
      grid.get(cell.row)!.set(cell.col, {
        raw,
        num: typeof rv === "number" && Number.isFinite(rv) ? rv : undefined,
        inlineSuffixScaled: Boolean(cell.inlineSuffixScaled),
        isPctFmt: Boolean(cell.isPercentFmt),
        addr,
        err: isErr || isNonFinite || isErrorToken(raw),
        errRaw: isNonFinite ? "#NUM!" : (errTok || (isErrorToken(raw) ? raw.trim() : "#ERR!")),
        staleCache: cell.staleCheckStatus === "STALE_CACHE",
      });
    }

    for (let r = 1; r <= Math.min(maxRow, 5); r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      for (const c of rm.values()) {
        if (c.raw && c.num === undefined) topTexts.push(c.raw);
      }
    }

    const banner = topTexts.join(" ");
    const hasCreditBanner = /\b(?:credit\s+(?:rating|profile|metrics|memo|capacity|summary|stress)|covenant\s+(?:headroom|compliance|matrix)|maturity\s+(?:wall|profile|schedule)|debt\s+capacity|leveraged\s+finance)\b/i.test(banner);
    if (!hasCreditBanner && /\b(?:sotp|sum[\s-]+of[\s-]+the[\s-]+parts|liquidation\s+preference|exit\s+waterfall|football[\s-]*field|public\s+comps|cap\s+table)\b/i.test(banner)) {
      continue;
    }

    const sheetScale = detectScale(banner) ?? 1;
    const sheetCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();

    const metrics: Partial<Record<CreditMetricKey, MetricEntry>> = {};
    const maturities: RawMaturityEntry[] = [];
    const negativeMaturities: RawMaturityEntry[] = [];
    let maturityTotal: MetricEntry | undefined;
    const formulaErrors: ParsedCreditData["formulaErrors"] = [];
    const warnings: string[] = [];

    let inMaturitySection = false;
    let horizMaturityYears: Map<number, { label: string; yearNum?: number }> | null = null;
    let horizMaturityTotalCol: number | undefined;

    // RT121-08 + RT121-09: Dynamically track active data column (LTM / Current / Rightmost non-covenant) AND covenant column at ANY row!
    let activeActualCol: number | undefined;
    let activeCovCol: number | undefined;
    let activeCovHdrText = "Covenant";

    for (let r = 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm || rm.size === 0) continue;

      // RT121-02 + RT121-14: Scan EVERY cell in EVERY row for formula errors & STALE_CACHE BEFORE any continue exits!
      const rowFirstText = rm.get(1)?.raw.trim() || rm.get(2)?.raw.trim() || `Row ${r}`;
      for (let c = 1; c <= maxCol; c++) {
        const vc = rm.get(c);
        if (!vc) continue;
        if (vc.err) {
          formulaErrors.push({
            category: isErrorToken(rowFirstText) ? `Row ${r}` : rowFirstText,
            colLabel: c === 1 ? "Label" : `Col ${c}`,
            raw: vc.errRaw || "#ERR!",
            ref: { sheet: sheet.name, address: vc.addr, label: `${isErrorToken(rowFirstText) ? `Row ${r}` : rowFirstText} — Col ${c}` },
          });
        } else if (vc.staleCache) {
          warnings.push(`Stale cached formula value at ${sheet.name}!${vc.addr} (${rowFirstText}); audited recomputed value.`);
        }
      }

      // Detect horizontal maturity year header row (e.g. ["Maturity Schedule", "2026", "2027", "2028", "Total"])
      const yearCols = new Map<number, { label: string; yearNum?: number }>();
      let candHorizTotalCol: number | undefined;
      for (let c = 2; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell || cell.err) continue;
        const txt = cell.raw.trim();
        const ym = txt.match(/^(?:fy)?\s*(20[2-4]\d)(\+|(?:\s*(?:&|and)\s*thereafter)?)?$/i);
        if (ym) {
          yearCols.set(c, { label: txt, yearNum: Number(ym[1]) });
        } else if (/^(?:thereafter|beyond|later)$/i.test(txt) && yearCols.size >= 2) {
          yearCols.set(c, { label: txt });
        } else if (/^total\b/i.test(txt) && yearCols.size >= 2) {
          candHorizTotalCol = c;
        }
      }
      if (yearCols.size >= 3) {
        const firstLbl = rm.get(1)?.raw ?? "";
        if (inMaturitySection || /\b(?:maturit|debt\s+schedule|refinanc|repayment|amort)/i.test(firstLbl + " " + banner)) {
          horizMaturityYears = yearCols;
          horizMaturityTotalCol = candHorizTotalCol;
          inMaturitySection = true;
          continue;
        }
      }

      // RT121-08 + RT121-09: Detect table header rows (e.g. ["Metric", "FY2023", "FY2024", "LTM", "Covenant Limit"]) at ANY row!
      let hdrActualCand: number | undefined;
      let hdrLtmCand: number | undefined;
      let hdrCovCand: number | undefined;
      let hdrCovTxt = "Covenant";
      let hdrPeriodCount = 0;
      let hasTextCols = 0;
      for (let c = 2; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell || cell.err || cell.num !== undefined || !cell.raw.trim()) continue;
        const txt = cell.raw.trim();
        hasTextCols++;
        if (isCovenantHeaderText(txt)) {
          hdrCovCand = c;
          hdrCovTxt = txt;
        } else if (/\b(?:ltm|ttm|pro\s+forma|pf|current|actual|latest)\b/i.test(txt)) {
          hdrLtmCand = c;
          hdrPeriodCount++;
        } else if (/^(?:fy|cy|q[1-4])?\s*20\d{2}[ae]?$/i.test(txt)) {
          hdrActualCand = c; // rightmost calendar period!
          hdrPeriodCount++;
        }
      }
      if (hdrCovCand !== undefined || hdrPeriodCount >= 2 || (hdrLtmCand !== undefined && hasTextCols >= 1)) {
        const c1Txt = rm.get(1)?.raw.trim() ?? "";
        if (!classifyCreditRowLabel(c1Txt)) {
          if (hdrLtmCand !== undefined) activeActualCol = hdrLtmCand;
          else if (hdrActualCand !== undefined) activeActualCol = hdrActualCand;
          if (hdrCovCand !== undefined) {
            activeCovCol = hdrCovCand;
            activeCovHdrText = hdrCovTxt;
          }
          continue;
        }
      }

      // First non-empty text cell in cols 1..2 as row label
      let rowLabel = "";
      let labelCol = 1;
      for (let c = 1; c <= Math.min(2, maxCol); c++) {
        const cell = rm.get(c);
        if (!cell || cell.err) continue;
        if (cell.raw.trim() && cell.num === undefined && !isErrorToken(cell.raw)) {
          rowLabel = cell.raw.trim();
          labelCol = c;
          break;
        }
      }

      // RT121-24: Inspect cols 1..2 for numeric integer year cells (2024..2045) in vertical maturity section!
      if (!rowLabel && inMaturitySection) {
        for (let c = 1; c <= Math.min(2, maxCol); c++) {
          const cell = rm.get(c);
          if (cell && !cell.err && cell.num !== undefined && cell.num >= 2024 && cell.num <= 2045 && Number.isInteger(cell.num)) {
            rowLabel = String(cell.num);
            labelCol = c;
            break;
          }
        }
      }
      if (!rowLabel) continue;

      // RT121-02: Exclude `^total\b` from section-start check so "Total Scheduled Maturities" falls through to total extraction & resets inMaturitySection!
      if (
        !/^total\b/i.test(rowLabel) &&
        /\b(?:debt\s+maturity|maturity\s+(?:schedule|profile|wall)|scheduled\s+maturities)\b/i.test(rowLabel)
      ) {
        inMaturitySection = true;
        if (!horizMaturityYears) continue;
      }

      // RT121-12 + RT121-24: Horizontal maturity row extraction (incl. "Debt Maturing", "Scheduled Maturing", and trailing Total col!)
      if (
        horizMaturityYears &&
        /\b(?:total\s+maturit(?:y|ies)|debt\s+matur(?:ing|ity|ities)|scheduled\s+matur(?:ing|ity|ities)|principal\s+due|maturities)\b/i.test(rowLabel)
      ) {
        const rowScale = detectScale(rowLabel) ?? sheetScale;
        for (const [colIdx, yInfo] of horizMaturityYears.entries()) {
          const vc = rm.get(colIdx);
          if (!vc || vc.err) continue;
          let v: number | undefined;
          if (vc.num !== undefined) v = vc.inlineSuffixScaled ? vc.num : vc.num * rowScale;
          else {
            const pt = parseCreditNumber(vc.raw, "MONEY");
            if (pt) v = pt.hasInlineMult ? pt.value : pt.value * rowScale;
          }
          if (v !== undefined && Number.isFinite(v)) {
            const entry: RawMaturityEntry = {
              yearLabel: yInfo.label,
              yearNum: yInfo.yearNum,
              amount: v,
              ref: { sheet: sheet.name, address: vc.addr, label: `Maturity ${yInfo.label}` },
            };
            if (v < 0) negativeMaturities.push(entry);
            else maturities.push(entry);
          }
        }
        if (horizMaturityTotalCol !== undefined) {
          const tvc = rm.get(horizMaturityTotalCol);
          if (tvc && !tvc.err) {
            const tv = tvc.num !== undefined ? (tvc.inlineSuffixScaled ? tvc.num : tvc.num * rowScale) : (() => { const pt = parseCreditNumber(tvc.raw, "MONEY"); return pt ? (pt.hasInlineMult ? pt.value : pt.value * rowScale) : undefined; })();
            if (tv !== undefined && Number.isFinite(tv)) {
              maturityTotal = { value: tv, label: "Total Maturities", ref: { sheet: sheet.name, address: tvc.addr, label: "Total Maturities" } };
            }
          }
        }
        horizMaturityYears = null;
        horizMaturityTotalCol = undefined;
        inMaturitySection = false;
        continue;
      }

      // Vertical maturity total row -> extract & RESET inMaturitySection = false!
      if (inMaturitySection && /^total\s+(?:maturities|scheduled\s+maturities|debt\s+maturities)\b/i.test(rowLabel)) {
        const vc = rm.get(labelCol + 1);
        if (vc && !vc.err) {
          let v: number | undefined;
          if (vc.num !== undefined) v = vc.inlineSuffixScaled ? vc.num : vc.num * sheetScale;
          else {
            const pt = parseCreditNumber(vc.raw, "MONEY");
            if (pt) v = pt.hasInlineMult ? pt.value : pt.value * sheetScale;
          }
          if (v !== undefined && Number.isFinite(v)) {
            maturityTotal = { value: v, label: rowLabel, ref: { sheet: sheet.name, address: vc.addr, label: rowLabel } };
          }
        }
        inMaturitySection = false;
        continue;
      }

      // Vertical maturity bucket row (e.g. "2026", "2027", "2030+")
      const vertYrM = rowLabel.match(/^(?:fy)?\s*(20[2-4]\d)(\+|(?:\s*(?:&|and)\s*thereafter)?)?$/i);
      if (inMaturitySection && (vertYrM || /^(?:thereafter|beyond|later)$/i.test(rowLabel))) {
        const vc = rm.get(labelCol + 1);
        if (vc && !vc.err) {
          let v: number | undefined;
          if (vc.num !== undefined) v = vc.inlineSuffixScaled ? vc.num : vc.num * sheetScale;
          else {
            const pt = parseCreditNumber(vc.raw, "MONEY");
            if (pt) v = pt.hasInlineMult ? pt.value : pt.value * sheetScale;
          }
          if (v !== undefined && Number.isFinite(v)) {
            const entry: RawMaturityEntry = {
              yearLabel: rowLabel,
              yearNum: vertYrM ? Number(vertYrM[1]) : undefined,
              amount: v,
              ref: { sheet: sheet.name, address: vc.addr, label: `Maturity ${rowLabel}` },
            };
            if (v < 0) negativeMaturities.push(entry);
            else maturities.push(entry);
          }
        }
        continue;
      }

      // Non-year section header resets inMaturitySection!
      if (inMaturitySection && rm.size === 1) {
        inMaturitySection = false;
      }

      const key = classifyCreditRowLabel(rowLabel);
      if (!key) continue;

      const isMoney = CREDIT_MONEY_KEYS.has(key);
      const isPct = CREDIT_PCT_KEYS.has(key);
      const kind: "MONEY" | "MULTIPLE" | "PCT" = isMoney ? "MONEY" : isPct ? "PCT" : "MULTIPLE";
      const rowScale = isMoney ? (detectScale(rowLabel) ?? sheetScale) : 1;

      // RT121-08: Prefer activeActualCol (LTM/Current/Rightmost period), else fallback to labelCol+1..labelCol+2 (skipping activeCovCol!)
      const valColsToTry: number[] = [];
      if (activeActualCol !== undefined && activeActualCol > labelCol) valColsToTry.push(activeActualCol);
      for (let c = labelCol + 1; c <= Math.min(maxCol, labelCol + 2); c++) {
        if (c !== activeActualCol && c !== activeCovCol) valColsToTry.push(c);
      }

      // RT121-03: Never let a later row silently overwrite an already-extracted core metric!
      if (!metrics[key]) {
        for (const c of valColsToTry) {
          const vc = rm.get(c);
          if (!vc) continue;
          if (vc.err) break;
          const ref: CreditAuditRef = { sheet: sheet.name, address: vc.addr, label: rowLabel };
          if (vc.num !== undefined) {
            const val = isPct
              ? (vc.isPctFmt ? vc.num * 100 : Math.abs(vc.num) < 1.0 ? vc.num * 100 : vc.num)
              : (vc.inlineSuffixScaled ? vc.num : vc.num * rowScale);
            metrics[key] = { value: val, label: rowLabel, ref };
            break;
          }
          const pt = parseCreditNumber(vc.raw, kind);
          if (pt) {
            const val = isPct
              ? (pt.isPct ? pt.value : Math.abs(pt.value) < 1.0 ? pt.value * 100 : pt.value)
              : (pt.hasInlineMult ? pt.value : pt.value * rowScale);
            metrics[key] = { value: val, label: rowLabel, ref };
            break;
          }
        }
      }

      // RT121-09 + RT121-23: Extract inline covenant threshold from activeCovCol (works at ANY row, incl. TOTAL_LIQUIDITY -> MIN_LIQ_COV!)
      if (activeCovCol !== undefined && activeCovCol > labelCol) {
        const covKeyMap: Partial<Record<CreditMetricKey, CreditMetricKey>> = {
          GROSS_LEVERAGE: "MAX_LEV_COV",
          NET_LEVERAGE: "MAX_NET_LEV_COV",
          FIRST_LIEN_LEVERAGE: "MAX_1L_LEV_COV",
          FIRST_LIEN_NET_LEVERAGE: "MAX_1L_NET_LEV_COV",
          INTEREST_COVERAGE: "MIN_INT_COV",
          FCCR: "MIN_FCCR_COV",
          TOTAL_LIQUIDITY: "MIN_LIQ_COV",
        };
        const covKey = covKeyMap[key];
        if (covKey && !metrics[covKey]) {
          const cvc = rm.get(activeCovCol);
          if (cvc && !cvc.err) {
            const covIsMoney = covKey === "MIN_LIQ_COV";
            const covKind: "MONEY" | "MULTIPLE" = covIsMoney ? "MONEY" : "MULTIPLE";
            let cVal: number | undefined;
            if (cvc.num !== undefined) {
              cVal = covIsMoney ? (cvc.inlineSuffixScaled ? cvc.num : cvc.num * rowScale) : cvc.num;
            } else {
              const pt = parseCreditNumber(cvc.raw, covKind);
              if (pt) cVal = covIsMoney ? (pt.hasInlineMult ? pt.value : pt.value * rowScale) : pt.value;
            }
            if (cVal !== undefined && Number.isFinite(cVal) && cVal > 0) {
              metrics[covKey] = {
                value: cVal,
                label: `${rowLabel} (${activeCovHdrText})`,
                ref: { sheet: sheet.name, address: cvc.addr, label: `${rowLabel} — ${activeCovHdrText}` },
              };
            }
          }
        }
      }
    }

    // RT121-16: Tighten signature so plain 3-statement models (EBITDA + Debt + Cash + Interest Coverage with zero credit banner/leverage/covenant/maturity) return INCOMPLETE!
    const hasCoreInputs =
      metrics.LTM_EBITDA !== undefined &&
      (metrics.TOTAL_DEBT !== undefined || metrics.NET_DEBT !== undefined || metrics.FIRST_LIEN_DEBT !== undefined);
    const hasCreditSpecificItem =
      metrics.GROSS_LEVERAGE !== undefined ||
      metrics.NET_LEVERAGE !== undefined ||
      metrics.FIRST_LIEN_LEVERAGE !== undefined ||
      metrics.FIRST_LIEN_NET_LEVERAGE !== undefined ||
      metrics.FCCR !== undefined ||
      metrics.MAX_LEV_COV !== undefined ||
      metrics.MAX_NET_LEV_COV !== undefined ||
      metrics.MAX_1L_LEV_COV !== undefined ||
      metrics.MAX_1L_NET_LEV_COV !== undefined ||
      metrics.MIN_INT_COV !== undefined ||
      metrics.MIN_FCCR_COV !== undefined ||
      metrics.MIN_LIQ_COV !== undefined ||
      maturities.length >= 2 ||
      negativeMaturities.length > 0;
    if (!(hasCoreInputs && (hasCreditBanner || hasCreditSpecificItem))) continue;

    const score = Object.keys(metrics).length * 3 + maturities.length * 2 + (hasCreditBanner ? 10 : 0);
    candidates.push({
      score,
      data: {
        sheetName: sheet.name,
        currency: sheetCcy,
        moneyScale: sheetScale,
        metrics,
        maturities,
        negativeMaturities,
        maturityTotal,
        formulaErrors,
        warnings,
      },
    });
  }

  if (candidates.length === 0) return null;
  candidates.sort((a, b) => b.score - a.score);
  const best = candidates[0]!.data;
  if (candidates.length > 1) {
    const others = candidates.slice(1).map((c) => `"${c.data.sheetName}"`).join(", ");
    best.warnings.push(`Multiple Credit Rating / Debt Capacity candidate sheets detected; audited "${best.sheetName}" (other sheets: ${others}).`);
  }
  return best;
}

/** RT121-15: Native PDF Table Extractor with full workbook parity (LTM column selection, inline covenants, vertical maturities, FIRST_LIEN_DEBT & strict signature)! */
function parseCreditRatingPdf(pdfDoc: PdfExtractionResult, overrideCcy?: string): ParsedCreditData | null {
  if (!pdfDoc.tables || pdfDoc.tables.length === 0) return null;
  const candidates: Array<{ data: ParsedCreditData; score: number }> = [];

  for (const ptbl of pdfDoc.tables) {
    const banner = `${ptbl.title ?? ""} ${ptbl.bannerText ?? ""}`;
    const hasCreditBanner = /\b(?:credit\s+(?:rating|profile|metrics|memo|capacity|summary|stress)|covenant\s+(?:headroom|compliance|matrix)|maturity\s+(?:wall|profile|schedule)|debt\s+capacity|lender)\b/i.test(banner);
    if (!hasCreditBanner && /\b(?:sotp|sum[\s-]+of[\s-]+the[\s-]+parts|liquidation\s+preference|exit\s+waterfall|football[\s-]*field|public\s+comps|cap\s+table)\b/i.test(banner)) {
      continue;
    }
    const rawScale = Number(ptbl.bannerScale ?? 1n);
    const tblScale = rawScale > 1 ? rawScale : (detectScale(banner) ?? 1);
    const tblCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();

    // Pick LTM/Current/rightmost non-covenant data column AND covenant column from ptbl.headers!
    let actualColIdx: number | undefined;
    let ltmColIdx: number | undefined;
    let covColIdx: number | undefined;
    let covHdrTxt = "Covenant";
    ptbl.headers.forEach((h, idx) => {
      if (idx === 0) return;
      if (isCovenantHeaderText(h)) {
        covColIdx = idx;
        covHdrTxt = h.trim();
      } else if (/\b(?:ltm|ttm|pro\s+forma|pf|current|actual|latest)\b/i.test(h)) {
        ltmColIdx = idx;
      } else if (/^(?:fy|cy|q[1-4])?\s*20\d{2}[ae]?$/i.test(h.trim())) {
        actualColIdx = idx;
      }
    });
    const preferredDataCol = ltmColIdx ?? actualColIdx;

    const metrics: Partial<Record<CreditMetricKey, MetricEntry>> = {};
    const maturities: RawMaturityEntry[] = [];
    const negativeMaturities: RawMaturityEntry[] = [];
    let maturityTotal: MetricEntry | undefined;
    const formulaErrors: ParsedCreditData["formulaErrors"] = [];
    let inMaturity = false;

    for (const row of ptbl.rows) {
      const name = (row.label ?? "").trim();
      if (!name) continue;
      for (const c of row.cells) {
        if (isErrorToken(c.rawText)) {
          formulaErrors.push({
            category: name,
            colLabel: ptbl.headers[c.colIndex] ?? `Col ${c.colIndex + 1}`,
            raw: c.rawText.trim(),
            ref: { sheet: `PDF p.${c.page}`, address: `R${c.rowIndex + 1}C${c.colIndex + 1}`, label: name },
          });
        }
      }

      if (!/^total\b/i.test(name) && /\b(?:debt\s+maturity|maturity\s+(?:schedule|profile|wall)|scheduled\s+maturities)\b/i.test(name)) {
        inMaturity = true;
        continue;
      }
      if (inMaturity && /^total\s+(?:maturities|scheduled\s+maturities|debt\s+maturities)\b/i.test(name)) {
        const tc = row.cells.find((x) => !isErrorToken(x.rawText));
        if (tc) {
          let v = Number(tc.parsed.valueMicro) / 1e6;
          if (tc.appliedScale === 1n && tblScale > 1 && tc.scaleSource === "none") v *= tblScale;
          if (Number.isFinite(v)) maturityTotal = { value: v, label: name, ref: { sheet: `PDF p.${tc.page}`, address: `R${tc.rowIndex + 1}C${tc.colIndex + 1}`, label: name } };
        }
        inMaturity = false;
        continue;
      }
      const yrM = name.match(/^(?:fy)?\s*(20[2-4]\d)(\+|(?:\s*(?:&|and)\s*thereafter)?)?$/i);
      if (inMaturity && (yrM || /^(?:thereafter|beyond|later)$/i.test(name))) {
        const mc = row.cells.find((x) => !isErrorToken(x.rawText));
        if (mc) {
          let v = Number(mc.parsed.valueMicro) / 1e6;
          if (mc.appliedScale === 1n && tblScale > 1 && mc.scaleSource === "none") v *= tblScale;
          if (Number.isFinite(v)) {
            const entry: RawMaturityEntry = {
              yearLabel: name,
              yearNum: yrM ? Number(yrM[1]) : undefined,
              amount: v,
              ref: { sheet: `PDF p.${mc.page}`, address: `R${mc.rowIndex + 1}C${mc.colIndex + 1}`, label: `Maturity ${name}` },
            };
            if (v < 0) negativeMaturities.push(entry);
            else maturities.push(entry);
          }
        }
        continue;
      }

      const key = classifyCreditRowLabel(name);
      if (!key) continue;
      const nonCovCells = row.cells.filter((x) => !isErrorToken(x.rawText) && x.colIndex !== covColIdx);
      const dataCell =
        (preferredDataCol !== undefined ? nonCovCells.find((x) => x.colIndex === preferredDataCol) : undefined) ??
        nonCovCells[nonCovCells.length - 1];
      if (dataCell && !metrics[key]) {
        const isMoney = CREDIT_MONEY_KEYS.has(key);
        const isPct = CREDIT_PCT_KEYS.has(key);
        let val = isMoney ? Number(dataCell.parsed.valueMicro) / 1e6 : Number(dataCell.parsed.displayedValueMicro) / 1e6;
        if (isMoney && dataCell.appliedScale === 1n && tblScale > 1 && dataCell.scaleSource === "none") val *= detectScale(name) ?? tblScale;
        if (isPct && !dataCell.parsed.isPercent && Math.abs(val) < 1.0) val *= 100;
        if (Number.isFinite(val)) {
          metrics[key] = {
            value: val,
            label: name,
            ref: { sheet: `PDF p.${dataCell.page}`, address: `R${dataCell.rowIndex + 1}C${dataCell.colIndex + 1}`, label: name },
          };
        }
      }
      if (covColIdx !== undefined) {
        const covKeyMap: Partial<Record<CreditMetricKey, CreditMetricKey>> = {
          GROSS_LEVERAGE: "MAX_LEV_COV",
          NET_LEVERAGE: "MAX_NET_LEV_COV",
          FIRST_LIEN_LEVERAGE: "MAX_1L_LEV_COV",
          FIRST_LIEN_NET_LEVERAGE: "MAX_1L_NET_LEV_COV",
          INTEREST_COVERAGE: "MIN_INT_COV",
          FCCR: "MIN_FCCR_COV",
          TOTAL_LIQUIDITY: "MIN_LIQ_COV",
        };
        const covKey = covKeyMap[key];
        const covCell = row.cells.find((x) => x.colIndex === covColIdx && !isErrorToken(x.rawText));
        if (covKey && covCell && !metrics[covKey]) {
          const isMoney = covKey === "MIN_LIQ_COV";
          let cv = isMoney ? Number(covCell.parsed.valueMicro) / 1e6 : Number(covCell.parsed.displayedValueMicro) / 1e6;
          if (isMoney && covCell.appliedScale === 1n && tblScale > 1 && covCell.scaleSource === "none") cv *= tblScale;
          if (Number.isFinite(cv) && cv > 0) {
            metrics[covKey] = {
              value: cv,
              label: `${name} (${covHdrTxt})`,
              ref: { sheet: `PDF p.${covCell.page}`, address: `R${covCell.rowIndex + 1}C${covCell.colIndex + 1}`, label: `${name} — ${covHdrTxt}` },
            };
          }
        }
      }
    }

    const hasCore =
      metrics.LTM_EBITDA !== undefined &&
      (metrics.TOTAL_DEBT !== undefined || metrics.NET_DEBT !== undefined || metrics.FIRST_LIEN_DEBT !== undefined);
    const hasCreditSig =
      hasCreditBanner ||
      metrics.GROSS_LEVERAGE !== undefined ||
      metrics.NET_LEVERAGE !== undefined ||
      metrics.FIRST_LIEN_LEVERAGE !== undefined ||
      metrics.FIRST_LIEN_NET_LEVERAGE !== undefined ||
      metrics.FCCR !== undefined ||
      metrics.MAX_LEV_COV !== undefined ||
      metrics.MAX_NET_LEV_COV !== undefined ||
      metrics.MIN_INT_COV !== undefined ||
      maturities.length >= 2;
    if (!(hasCore && hasCreditSig)) continue;
    const score = Object.keys(metrics).length * 3 + maturities.length * 2 + (hasCreditBanner ? 10 : 0);
    candidates.push({
      score,
      data: {
        sheetName: ptbl.title || `PDF p.${ptbl.page}`,
        currency: tblCcy,
        moneyScale: tblScale,
        metrics,
        maturities,
        negativeMaturities,
        maturityTotal,
        formulaErrors,
        warnings: [],
      },
    });
  }

  if (candidates.length === 0) return null;
  candidates.sort((a, b) => b.score - a.score);
  return candidates[0]!.data;
}

/** Institutional S&P / Moody's Synthetic Credit Rating Mapping (AA..CCC), with immediate CCC for negative/zero EBITDA! */
function computeSyntheticRating(
  netLevX: number | undefined,
  intCovX: number | undefined,
  fcfToDebtPct: number | undefined,
  isDistressedEbitda: boolean,
  hasInvalidNegativeDebt: boolean,
): CreditRatingMetrics["syntheticRating"] {
  if (hasInvalidNegativeDebt) return "N/A";
  if (isDistressedEbitda) return "CCC";
  if (netLevX === undefined && intCovX === undefined) return "N/A";
  const scores: number[] = [];
  if (netLevX !== undefined) {
    if (netLevX <= 1.0) scores.push(6);
    else if (netLevX <= 2.0) scores.push(5);
    else if (netLevX <= 3.0) scores.push(4);
    else if (netLevX <= 4.5) scores.push(3);
    else if (netLevX <= 6.0) scores.push(2);
    else scores.push(1);
  }
  if (intCovX !== undefined) {
    if (intCovX >= 12.0) scores.push(6);
    else if (intCovX >= 8.0) scores.push(5);
    else if (intCovX >= 5.0) scores.push(4);
    else if (intCovX >= 3.0) scores.push(3);
    else if (intCovX >= 1.5) scores.push(2);
    else scores.push(1);
  }
  if (fcfToDebtPct !== undefined) {
    if (fcfToDebtPct >= 35) scores.push(6);
    else if (fcfToDebtPct >= 22) scores.push(5);
    else if (fcfToDebtPct >= 14) scores.push(4);
    else if (fcfToDebtPct >= 8) scores.push(3);
    else if (fcfToDebtPct >= 2) scores.push(2);
    else scores.push(1);
  }
  const avg = scores.reduce((a, b) => a + b, 0) / scores.length;
  if (avg >= 5.5) return "AA";
  if (avg >= 4.5) return "A";
  if (avg >= 3.5) return "BBB";
  if (avg >= 2.5) return "BB";
  if (avg >= 1.5) return "B";
  return "CCC";
}

function scoreToCreditGrade(score: number): CreditRatingMetrics["creditGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runCreditRatingCapacityAudit(
  input: CreditRatingAuditInput,
  options: CreditRatingAuditOptions = {},
): CreditRatingCapacityReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "credit_memo.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const optWarnings: string[] = [];

  // RT121-25: Warn when shock options are out of range and reset to defaults!
  let ebitdaShockPct = 20;
  if (options.ebitdaShockPct !== undefined) {
    if (Number.isFinite(options.ebitdaShockPct) && options.ebitdaShockPct >= 0 && options.ebitdaShockPct < 95) {
      ebitdaShockPct = options.ebitdaShockPct;
    } else {
      optWarnings.push(`Ignored out-of-range ebitdaShockPct (${String(options.ebitdaShockPct)}); defaulted to 20%.`);
    }
  }
  let rateShockBps = 200;
  if (options.rateShockBps !== undefined) {
    if (Number.isFinite(options.rateShockBps) && options.rateShockBps >= 0 && options.rateShockBps <= 2000) {
      rateShockBps = options.rateShockBps;
    } else {
      optWarnings.push(`Ignored out-of-range rateShockBps (${String(options.rateShockBps)}); defaulted to 200 bps.`);
    }
  }

  const parsed =
    (input.xlsxModel ? parseCreditRatingWorkbook(input.xlsxModel, options.currency) : null) ??
    (input.pdfDoc ? parseCreditRatingPdf(input.pdfDoc, options.currency) : null);

  if (!parsed) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency: (options.currency || "USD").toUpperCase(),
        syntheticRating: "N/A",
        ebitdaShockPct,
        rateShockBps,
        creditScore: 0,
        creditGrade: "N/A",
      },
      covenants: [],
      maturities: [],
      checks: [],
      warnings: [...optWarnings, "No Institutional Credit Rating, Leverage, Covenant Headroom or Maturity Wall table detected."],
    };
  }

  const ccy = parsed.currency;
  const warnings = [...optWarnings, ...parsed.warnings];
  const checks: CreditAuditCheck[] = [];
  const covenants: CreditCovenantItem[] = [];
  let seq = 1;
  const pushCheck = (c: Omit<CreditAuditCheck, "id" | "currency">) => {
    checks.push({ id: `CRD-${seq++}`, currency: ccy, ...c });
  };

  const m = parsed.metrics;
  const anchorMoney = Math.max(1, Math.abs(m.TOTAL_DEBT?.value ?? m.LTM_EBITDA?.value ?? 1));
  const defaultTol = Math.max(100, parsed.moneyScale * 0.0005);
  const floatEpsFloor = Math.max(1e-6, anchorMoney * 1e-9);
  const tol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(floatEpsFloor, options.materiality)
      : defaultTol;

  // 0. Formula Error Checks
  for (const fe of parsed.formulaErrors) {
    pushCheck({
      kind: "CREDIT_EVAL_ERROR",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      category: fe.category,
      title: `Formula Error in ${fe.category} (${fe.colLabel})`,
      detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluates to ${fe.raw}.`,
      unit: "MONEY",
      refs: [fe.ref],
    });
  }

  const ebitda = m.LTM_EBITDA?.value;
  const totalDebt = m.TOTAL_DEBT?.value;
  const firstLienDebt = m.FIRST_LIEN_DEBT?.value;
  const cash = m.CASH?.value;
  const interest = m.INTEREST_EXPENSE?.value;
  const capex = m.CAPEX?.value;
  const cashTaxes = m.CASH_TAXES?.value;
  const mandatoryAmort = m.MANDATORY_AMORT?.value;

  // RT121-11: Capital-Structure Sanity Checks (negative Total Debt / 1L Debt / Cash, 1L > Total Debt, negative maturities!)
  const hasInvalidNegativeDebt = (totalDebt !== undefined && totalDebt < 0) || (firstLienDebt !== undefined && firstLienDebt < 0);
  if (totalDebt !== undefined && totalDebt < 0) {
    pushCheck({
      kind: "CREDIT_LEVERAGE_AND_COVERAGE",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      category: "Capital Structure",
      title: "Negative Total Debt Balance",
      detail: `Total Debt is reported as ${formatCreditMoney(totalDebt, ccy)} (must be non-negative).`,
      expectedValue: 0,
      actualValue: totalDebt,
      variance: totalDebt,
      unit: "MONEY",
      refs: [m.TOTAL_DEBT!.ref],
    });
  }
  if (firstLienDebt !== undefined && firstLienDebt < 0) {
    pushCheck({
      kind: "CREDIT_LEVERAGE_AND_COVERAGE",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      category: "Capital Structure",
      title: "Negative First-Lien Debt Balance",
      detail: `First-Lien Debt is reported as ${formatCreditMoney(firstLienDebt, ccy)} (must be non-negative).`,
      expectedValue: 0,
      actualValue: firstLienDebt,
      variance: firstLienDebt,
      unit: "MONEY",
      refs: [m.FIRST_LIEN_DEBT!.ref],
    });
  }
  if (cash !== undefined && cash < 0) {
    pushCheck({
      kind: "CREDIT_LEVERAGE_AND_COVERAGE",
      status: "FAIL",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      category: "Capital Structure",
      title: "Negative Unrestricted Cash Balance",
      detail: `Unrestricted Cash is reported as ${formatCreditMoney(cash, ccy)} (overdraft/negative cash).`,
      expectedValue: 0,
      actualValue: cash,
      variance: cash,
      unit: "MONEY",
      refs: [m.CASH!.ref],
    });
  }
  if (firstLienDebt !== undefined && totalDebt !== undefined && totalDebt >= 0 && firstLienDebt > totalDebt + tol) {
    pushCheck({
      kind: "CREDIT_LEVERAGE_AND_COVERAGE",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      category: "Capital Structure",
      title: "First-Lien Debt Exceeds Total Debt",
      detail: `First-Lien Debt (${formatCreditMoney(firstLienDebt, ccy)}) exceeds Total Debt (${formatCreditMoney(totalDebt, ccy)}).`,
      expectedValue: totalDebt,
      actualValue: firstLienDebt,
      variance: firstLienDebt - totalDebt,
      unit: "MONEY",
      refs: [m.FIRST_LIEN_DEBT!.ref, m.TOTAL_DEBT!.ref],
    });
  }
  for (const nm of parsed.negativeMaturities) {
    pushCheck({
      kind: "CREDIT_MATURITY_WALL",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      category: "Maturity Wall",
      title: `Negative Scheduled Debt Maturity (${nm.yearLabel})`,
      detail: `Maturity bucket ${nm.yearLabel} reports negative principal maturing (${formatCreditMoney(nm.amount, ccy)}).`,
      expectedValue: 0,
      actualValue: nm.amount,
      variance: nm.amount,
      unit: "MONEY",
      refs: [nm.ref],
    });
  }

  // RT121-17: Validate FLOATING_DEBT_PCT bounds [0%, 100%]!
  if (m.FLOATING_DEBT_PCT !== undefined && (m.FLOATING_DEBT_PCT.value < 0 || m.FLOATING_DEBT_PCT.value > 100.01)) {
    pushCheck({
      kind: "CREDIT_DOWNSIDE_STRESS",
      status: "FAIL",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      category: "Interest Rate Exposure",
      title: `Out-of-Range Floating-Rate Debt % (${m.FLOATING_DEBT_PCT.value.toFixed(1)}%)`,
      detail: `Floating-Rate Debt % must be within [0%, 100%] (reported ${m.FLOATING_DEBT_PCT.value.toFixed(1)}%); clamped for rate shock stress.`,
      expectedValue: 100,
      actualValue: m.FLOATING_DEBT_PCT.value,
      variance: m.FLOATING_DEBT_PCT.value - 100,
      unit: "PCT",
      refs: [m.FLOATING_DEBT_PCT.ref],
    });
  }

  // 1. Net Debt Reconciliation (Total Debt - Cash === Stated Net Debt)
  const computedNetDebt = totalDebt !== undefined && cash !== undefined ? totalDebt - Math.max(0, cash) : m.NET_DEBT?.value;
  if (totalDebt !== undefined && cash !== undefined && m.NET_DEBT !== undefined) {
    const diff = m.NET_DEBT.value - computedNetDebt!;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "CREDIT_LEVERAGE_AND_COVERAGE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      category: "Capital Structure",
      title: "Net Debt Reconciliation (Total Debt − Cash === Stated Net Debt)",
      detail: `${formatCreditMoney(totalDebt, ccy)} − ${formatCreditMoney(Math.max(0, cash), ccy)} = ${formatCreditMoney(computedNetDebt!, ccy)} vs Stated Net Debt ${formatCreditMoney(m.NET_DEBT.value, ccy)}.`,
      expectedValue: computedNetDebt,
      actualValue: m.NET_DEBT.value,
      variance: diff,
      unit: "MONEY",
      refs: [m.TOTAL_DEBT!.ref, m.CASH!.ref, m.NET_DEBT.ref],
    });
  }

  // 2. Credit Ratio Proofs (RT121-01 negative/zero EBITDA + RT121-04 negative cash-outflow Interest + RT121-10 1L Net vs Gross!)
  const isDistressedEbitda =
    ebitda !== undefined &&
    ebitda <= 0 &&
    ((totalDebt !== undefined && totalDebt > 0) || (computedNetDebt !== undefined && computedNetDebt > 0) || (firstLienDebt !== undefined && firstLienDebt > 0));

  const grossLevX = totalDebt !== undefined && totalDebt >= 0 && ebitda !== undefined && ebitda > 0 ? totalDebt / ebitda : undefined;
  const netLevX = computedNetDebt !== undefined && !hasInvalidNegativeDebt && ebitda !== undefined && ebitda > 0 ? computedNetDebt / ebitda : undefined;
  const firstLienLevX = firstLienDebt !== undefined && firstLienDebt >= 0 && ebitda !== undefined && ebitda > 0 ? firstLienDebt / ebitda : undefined;
  const firstLienNetLevX =
    firstLienDebt !== undefined && firstLienDebt >= 0 && cash !== undefined && ebitda !== undefined && ebitda > 0
      ? (firstLienDebt - Math.max(0, cash)) / ebitda
      : undefined;
  // RT121-04: Accept negative cash-outflow Interest Expense (`interest !== 0`)!
  const intCovX = ebitda !== undefined && interest !== undefined && interest !== 0 ? ebitda / Math.abs(interest) : undefined;
  const fccrX =
    ebitda !== undefined && interest !== undefined && (Math.abs(interest) + Math.abs(mandatoryAmort ?? 0)) > 0
      ? (ebitda - Math.abs(capex ?? 0) - Math.abs(cashTaxes ?? 0)) / (Math.abs(interest) + Math.abs(mandatoryAmort ?? 0))
      : undefined;
  const fcfToDebtPct =
    ebitda !== undefined && totalDebt !== undefined && totalDebt > 0 && interest !== undefined
      ? ((ebitda - Math.abs(capex ?? 0) - Math.abs(interest) - Math.abs(cashTaxes ?? 0)) / totalDebt) * 100
      : undefined;

  const verifyRatio = (
    reported: MetricEntry | undefined,
    computed: number | undefined,
    title: string,
    exprDesc: string,
    extraRefs: Array<CreditAuditRef | undefined>,
    isLevRatio = false,
  ) => {
    if (!reported) return;
    if (computed === undefined) {
      // RT121-01: Flag fabricated finite leverage ratio when EBITDA <= 0!
      if (isLevRatio && isDistressedEbitda && reported.value > 0) {
        pushCheck({
          kind: "CREDIT_LEVERAGE_AND_COVERAGE",
          status: "FAIL",
          severity: "CRITICAL",
          sheetName: parsed.sheetName,
          category: "Credit Ratios",
          title: `${title} — Invalid Positive Leverage with Non-Positive EBITDA`,
          detail: `Reported ${reported.value.toFixed(2)}× despite LTM EBITDA = ${formatCreditMoney(ebitda!, ccy)} (leverage is N/M / distressed).`,
          actualValue: reported.value,
          unit: "MULTIPLE",
          refs: [reported.ref, ...extraRefs.filter((r): r is CreditAuditRef => r !== undefined)],
        });
      }
      return;
    }
    const diff = reported.value - computed;
    const ratioTol = Math.max(0.05, 0.01 * Math.abs(computed));
    const ok = Math.abs(diff) <= ratioTol;
    pushCheck({
      kind: "CREDIT_LEVERAGE_AND_COVERAGE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      category: "Credit Ratios",
      title,
      detail: `${exprDesc} = ${computed.toFixed(2)}× vs Reported ${reported.value.toFixed(2)}× (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)}×).`,
      expectedValue: computed,
      actualValue: reported.value,
      variance: diff,
      unit: "MULTIPLE",
      refs: [reported.ref, ...extraRefs.filter((r): r is CreditAuditRef => r !== undefined)],
    });
  };

  verifyRatio(m.GROSS_LEVERAGE, grossLevX, "Total Gross Leverage Proof (Total Debt ÷ EBITDA)", "Total Debt ÷ EBITDA", [m.TOTAL_DEBT?.ref, m.LTM_EBITDA?.ref], true);
  verifyRatio(m.NET_LEVERAGE, netLevX, "Total Net Leverage Proof (Net Debt ÷ EBITDA)", "Net Debt ÷ EBITDA", [m.NET_DEBT?.ref, m.LTM_EBITDA?.ref], true);
  verifyRatio(m.FIRST_LIEN_LEVERAGE, firstLienLevX, "First-Lien Gross Leverage Proof (1L Debt ÷ EBITDA)", "1L Debt ÷ EBITDA", [m.FIRST_LIEN_DEBT?.ref, m.LTM_EBITDA?.ref], true);
  verifyRatio(m.FIRST_LIEN_NET_LEVERAGE, firstLienNetLevX, "First-Lien Net Leverage Proof ((1L Debt − Cash) ÷ EBITDA)", "(1L Debt − Cash) ÷ EBITDA", [m.FIRST_LIEN_DEBT?.ref, m.CASH?.ref, m.LTM_EBITDA?.ref], true);
  verifyRatio(m.INTEREST_COVERAGE, intCovX, "Interest Coverage Proof (EBITDA ÷ Interest)", "EBITDA ÷ Interest", [m.LTM_EBITDA?.ref, m.INTEREST_EXPENSE?.ref]);
  verifyRatio(m.FCCR, fccrX, "Fixed Charge Coverage Ratio (FCCR) Proof", "(EBITDA − CapEx − Taxes) ÷ Fixed Charges", [m.LTM_EBITDA?.ref, m.CAPEX?.ref, m.INTEREST_EXPENSE?.ref, m.MANDATORY_AMORT?.ref]);

  if (m.FCF_TO_DEBT && fcfToDebtPct !== undefined) {
    const diff = m.FCF_TO_DEBT.value - fcfToDebtPct;
    const ok = Math.abs(diff) <= 0.5;
    pushCheck({
      kind: "CREDIT_LEVERAGE_AND_COVERAGE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      category: "Credit Ratios",
      title: "FCF / Total Debt Proof",
      detail: `Computed FCF / Debt = ${fcfToDebtPct.toFixed(1)}% vs Reported ${m.FCF_TO_DEBT.value.toFixed(1)}%.`,
      expectedValue: fcfToDebtPct,
      actualValue: m.FCF_TO_DEBT.value,
      variance: diff,
      unit: "PCT",
      refs: [m.FCF_TO_DEBT.ref, ...(m.LTM_EBITDA ? [m.LTM_EBITDA.ref] : []), ...(m.TOTAL_DEBT ? [m.TOTAL_DEBT.ref] : [])],
    });
  }

  // 3. Maintenance Covenant Headroom & Breach Tests (RT121-01, RT121-05, RT121-06, RT121-34)!
  const checkMaxLevCov = (name: string, actual: number | undefined, limit: number | undefined, refs: CreditAuditRef[], debtForCheck?: number) => {
    if (limit === undefined || limit <= 0) return;
    if (actual === undefined) {
      // RT121-01: Non-positive EBITDA with positive debt is an AUTOMATIC CRITICAL COVENANT BREACH!
      if (ebitda !== undefined && ebitda <= 0 && (debtForCheck ?? totalDebt ?? computedNetDebt ?? 0) > 0) {
        covenants.push({ name, kind: "MAX_LEVERAGE", actual: Number.POSITIVE_INFINITY, threshold: limit, ebitdaCushionPct: -100, status: "FAIL", refs });
        pushCheck({
          kind: "CREDIT_COVENANT_HEADROOM",
          status: "FAIL",
          severity: "CRITICAL",
          sheetName: parsed.sheetName,
          category: "Covenant Headroom",
          title: `${name} — COVENANT BREACH (Non-Positive EBITDA ${formatCreditMoney(ebitda, ccy)})`,
          detail: `COVENANT BREACH: LTM EBITDA (${formatCreditMoney(ebitda, ccy)}) is non-positive while carrying positive debt, violating ${limit.toFixed(2)}× maximum leverage covenant.`,
          expectedValue: limit,
          unit: "MULTIPLE",
          refs: [...refs, ...(m.LTM_EBITDA ? [m.LTM_EBITDA.ref] : [])],
        });
      }
      return;
    }
    const cushionPct = (1 - actual / limit) * 100;
    const breach = actual > limit + 1e-6;
    const tight = !breach && cushionPct < 15;
    const status: "PASS" | "WARNING" | "FAIL" = breach ? "FAIL" : tight ? "WARNING" : "PASS";
    covenants.push({ name, kind: "MAX_LEVERAGE", actual, threshold: limit, ebitdaCushionPct: cushionPct, status, refs });
    pushCheck({
      kind: "CREDIT_COVENANT_HEADROOM",
      status,
      severity: breach ? "CRITICAL" : tight ? "HIGH" : "INFO",
      sheetName: parsed.sheetName,
      category: "Covenant Headroom",
      title: `${name} (${actual.toFixed(2)}× vs ${limit.toFixed(2)}× Max — ${cushionPct.toFixed(1)}% EBITDA Cushion)`,
      detail: breach
        ? `COVENANT BREACH: ${name} at ${actual.toFixed(2)}× exceeds ${limit.toFixed(2)}× maximum covenant!`
        : tight
          ? `TIGHT HEADROOM: ${name} at ${actual.toFixed(2)}× leaves only ${cushionPct.toFixed(1)}% EBITDA cushion (<15% institutional buffer).`
          : `${name} at ${actual.toFixed(2)}× complies with ${limit.toFixed(2)}× max covenant (${cushionPct.toFixed(1)}% EBITDA cushion).`,
      expectedValue: limit,
      actualValue: actual,
      variance: actual - limit,
      unit: "MULTIPLE",
      refs,
    });
  };

  const checkMinCov = (name: string, actual: number | undefined, floor: number | undefined, refs: CreditAuditRef[]) => {
    if (actual === undefined || floor === undefined || floor <= 0) return;
    const cushionPct = actual > 0 ? (1 - floor / actual) * 100 : -100;
    const breach = actual < floor - 1e-6;
    const tight = !breach && cushionPct < 15;
    const status: "PASS" | "WARNING" | "FAIL" = breach ? "FAIL" : tight ? "WARNING" : "PASS";
    covenants.push({ name, kind: "MIN_COVERAGE", actual, threshold: floor, ebitdaCushionPct: cushionPct, status, refs });
    pushCheck({
      kind: "CREDIT_COVENANT_HEADROOM",
      status,
      severity: breach ? "CRITICAL" : tight ? "HIGH" : "INFO",
      sheetName: parsed.sheetName,
      category: "Covenant Headroom",
      title: `${name} (${actual.toFixed(2)}× vs ${floor.toFixed(2)}× Min — ${cushionPct.toFixed(1)}% Cushion)`,
      detail: breach
        ? `COVENANT BREACH: ${name} at ${actual.toFixed(2)}× falls below ${floor.toFixed(2)}× minimum covenant!`
        : tight
          ? `TIGHT HEADROOM: ${name} at ${actual.toFixed(2)}× leaves only ${cushionPct.toFixed(1)}% EBITDA cushion (<15% buffer).`
          : `${name} at ${actual.toFixed(2)}× complies with ${floor.toFixed(2)}× minimum covenant (${cushionPct.toFixed(1)}% cushion).`,
      expectedValue: floor,
      actualValue: actual,
      variance: actual - floor,
      unit: "MULTIPLE",
      refs,
    });
  };

  // RT121-05 + RT121-06: Evaluate Net Leverage AND Gross Leverage covenants INDEPENDENTLY (never else-if!), and fall back CLI --max-leverage to Gross if Net unavailable!
  const netLevLimit = m.MAX_NET_LEV_COV?.value ?? (netLevX !== undefined || computedNetDebt !== undefined ? options.maxLeverageCovenant : undefined);
  const grossLevLimit =
    m.MAX_LEV_COV?.value ??
    (netLevLimit === undefined && options.maxLeverageCovenant !== undefined ? options.maxLeverageCovenant : undefined);

  if (netLevLimit !== undefined) {
    checkMaxLevCov("Maximum Net Leverage Covenant", netLevX, netLevLimit, [
      ...(m.MAX_NET_LEV_COV ? [m.MAX_NET_LEV_COV.ref] : []),
      ...(m.NET_LEVERAGE ? [m.NET_LEVERAGE.ref] : m.NET_DEBT ? [m.NET_DEBT.ref] : []),
    ], computedNetDebt);
  }
  if (grossLevLimit !== undefined) {
    checkMaxLevCov("Maximum Total Gross Leverage Covenant", grossLevX, grossLevLimit, [
      ...(m.MAX_LEV_COV ? [m.MAX_LEV_COV.ref] : []),
      ...(m.GROSS_LEVERAGE ? [m.GROSS_LEVERAGE.ref] : m.TOTAL_DEBT ? [m.TOTAL_DEBT.ref] : []),
    ], totalDebt);
  }
  if (m.MAX_1L_LEV_COV !== undefined) {
    checkMaxLevCov("Maximum First-Lien Leverage Covenant", firstLienLevX, m.MAX_1L_LEV_COV.value, [
      m.MAX_1L_LEV_COV.ref,
      ...(m.FIRST_LIEN_LEVERAGE ? [m.FIRST_LIEN_LEVERAGE.ref] : []),
      ...(m.FIRST_LIEN_DEBT ? [m.FIRST_LIEN_DEBT.ref] : []),
    ], firstLienDebt);
  }
  if (m.MAX_1L_NET_LEV_COV !== undefined) {
    checkMaxLevCov("Maximum First-Lien Net Leverage Covenant", firstLienNetLevX, m.MAX_1L_NET_LEV_COV.value, [
      m.MAX_1L_NET_LEV_COV.ref,
      ...(m.FIRST_LIEN_NET_LEVERAGE ? [m.FIRST_LIEN_NET_LEVERAGE.ref] : []),
      ...(m.FIRST_LIEN_DEBT ? [m.FIRST_LIEN_DEBT.ref] : []),
    ], firstLienDebt !== undefined && cash !== undefined ? firstLienDebt - Math.max(0, cash) : firstLienDebt);
  }

  const minCovLimit = options.minCoverageCovenant ?? m.MIN_INT_COV?.value;
  if (minCovLimit !== undefined) {
    checkMinCov("Minimum Interest Coverage Covenant", intCovX, minCovLimit, [
      ...(m.MIN_INT_COV ? [m.MIN_INT_COV.ref] : []),
      ...(m.INTEREST_COVERAGE ? [m.INTEREST_COVERAGE.ref] : m.INTEREST_EXPENSE ? [m.INTEREST_EXPENSE.ref] : []),
    ]);
  }
  if (m.MIN_FCCR_COV !== undefined) {
    checkMinCov("Minimum Fixed Charge Coverage (FCCR) Covenant", fccrX, m.MIN_FCCR_COV.value, [
      m.MIN_FCCR_COV.ref,
      ...(m.FCCR ? [m.FCCR.ref] : []),
    ]);
  }
  if (m.MIN_LIQ_COV !== undefined && (m.TOTAL_LIQUIDITY !== undefined || cash !== undefined)) {
    const actualLiq = m.TOTAL_LIQUIDITY?.value ?? Math.max(0, cash!);
    const floorLiq = m.MIN_LIQ_COV.value;
    const headroom = actualLiq - floorLiq;
    const breach = actualLiq < floorLiq - tol;
    // RT121-34: Add <15% tight liquidity cushion WARNING tier!
    const tight = !breach && floorLiq > 0 && headroom / floorLiq < 0.15;
    const status: "PASS" | "WARNING" | "FAIL" = breach ? "FAIL" : tight ? "WARNING" : "PASS";
    covenants.push({
      name: "Minimum Liquidity Covenant",
      kind: "MIN_LIQUIDITY",
      actual: actualLiq,
      threshold: floorLiq,
      headroomAmount: headroom,
      status,
      refs: [m.MIN_LIQ_COV.ref, ...(m.TOTAL_LIQUIDITY ? [m.TOTAL_LIQUIDITY.ref] : m.CASH ? [m.CASH.ref] : [])],
    });
    pushCheck({
      kind: "CREDIT_COVENANT_HEADROOM",
      status,
      severity: breach ? "CRITICAL" : tight ? "HIGH" : "INFO",
      sheetName: parsed.sheetName,
      category: "Covenant Headroom",
      title: "Minimum Liquidity Covenant Compliance",
      detail: `Liquidity ${formatCreditMoney(actualLiq, ccy)} vs ${formatCreditMoney(floorLiq, ccy)} minimum (headroom ${formatCreditMoney(headroom, ccy)}).`,
      expectedValue: floorLiq,
      actualValue: actualLiq,
      variance: headroom,
      unit: "MONEY",
      refs: [m.MIN_LIQ_COV.ref, ...(m.TOTAL_LIQUIDITY ? [m.TOTAL_LIQUIDITY.ref] : m.CASH ? [m.CASH.ref] : [])],
    });
  }

  // 4. Debt Maturity Wall Footing & Refinancing Risk Screens (RT121-13: check BOTH totalDebt >= 0 AND maturityTotal independently!)
  const maturityBuckets: CreditMaturityBucket[] = [];
  let nearTermMaturityPct: number | undefined;
  let peakSingleYearMaturityPct: number | undefined;
  if (parsed.maturities.length > 0) {
    const matSum = parsed.maturities.reduce((a, b) => a + b.amount, 0);
    if (totalDebt !== undefined && totalDebt >= 0) {
      const diff = matSum - totalDebt;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "CREDIT_MATURITY_WALL",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "CRITICAL",
        sheetName: parsed.sheetName,
        category: "Maturity Wall",
        title: "Debt Maturity Schedule Footing (Sum of Maturities === Total Debt)",
        detail: `Sum of scheduled maturities (${formatCreditMoney(matSum, ccy)}) vs Total Debt (${formatCreditMoney(totalDebt, ccy)}); variance ${formatCreditMoney(diff, ccy)}.`,
        expectedValue: totalDebt,
        actualValue: matSum,
        variance: diff,
        unit: "MONEY",
        refs: [...(m.TOTAL_DEBT ? [m.TOTAL_DEBT.ref] : []), ...parsed.maturities.map((x) => x.ref)],
      });
    }
    if (parsed.maturityTotal !== undefined) {
      const tDiff = parsed.maturityTotal.value - matSum;
      if (Math.abs(tDiff) > tol || totalDebt === undefined) {
        const ok = Math.abs(tDiff) <= tol;
        pushCheck({
          kind: "CREDIT_MATURITY_WALL",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "HIGH",
          sheetName: parsed.sheetName,
          category: "Maturity Wall",
          title: "Scheduled Maturities Total Row Footing",
          detail: `Reported Total Maturities (${formatCreditMoney(parsed.maturityTotal.value, ccy)}) vs sum of maturity buckets (${formatCreditMoney(matSum, ccy)}); variance ${formatCreditMoney(tDiff, ccy)}.`,
          expectedValue: matSum,
          actualValue: parsed.maturityTotal.value,
          variance: tDiff,
          unit: "MONEY",
          refs: [parsed.maturityTotal.ref, ...parsed.maturities.map((x) => x.ref)],
        });
      }
    }

    const denom = matSum > 0 ? matSum : 0;
    const minYear = parsed.maturities.reduce((mn, x) => (x.yearNum !== undefined && x.yearNum < mn ? x.yearNum : mn), Infinity);
    let nearTermAmt = 0;
    let peakAmt = 0;
    let peakLabel = "";
    for (const mb of parsed.maturities) {
      const pct = denom > 0 ? (mb.amount / denom) * 100 : 0;
      maturityBuckets.push({ yearLabel: mb.yearLabel, yearNum: mb.yearNum, amount: mb.amount, sharePct: pct, ref: mb.ref });
      if (mb.yearNum !== undefined && Number.isFinite(minYear) && mb.yearNum <= minYear + 1 && !/\+|thereafter/i.test(mb.yearLabel)) {
        nearTermAmt += mb.amount;
      }
      if (!/\+|thereafter|beyond|later/i.test(mb.yearLabel) && mb.amount > peakAmt) {
        peakAmt = mb.amount;
        peakLabel = mb.yearLabel;
      }
    }
    if (denom > 0 && Number.isFinite(minYear)) {
      nearTermMaturityPct = (nearTermAmt / denom) * 100;
      if (nearTermMaturityPct > 35) {
        pushCheck({
          kind: "CREDIT_MATURITY_WALL",
          status: "WARNING",
          severity: "HIGH",
          sheetName: parsed.sheetName,
          category: "Maturity Wall",
          title: `Near-Term Refinancing Wall (${nearTermMaturityPct.toFixed(1)}% Maturing in 2 Years)`,
          detail: `${formatCreditMoney(nearTermAmt, ccy)} (${nearTermMaturityPct.toFixed(1)}% of total debt) matures within ${minYear}–${minYear + 1} (>35% refinancing cliff threshold).`,
          expectedValue: 35,
          actualValue: nearTermMaturityPct,
          variance: nearTermMaturityPct - 35,
          unit: "PCT",
          refs: parsed.maturities.filter((x) => x.yearNum !== undefined && x.yearNum <= minYear + 1).map((x) => x.ref),
        });
      }
    }
    if (denom > 0 && peakAmt > 0) {
      peakSingleYearMaturityPct = (peakAmt / denom) * 100;
      if (peakSingleYearMaturityPct > 45) {
        pushCheck({
          kind: "CREDIT_MATURITY_WALL",
          status: "WARNING",
          severity: "MEDIUM",
          sheetName: parsed.sheetName,
          category: "Maturity Wall",
          title: `Single-Year Refinancing Concentration (${peakSingleYearMaturityPct.toFixed(1)}% in ${peakLabel})`,
          detail: `${formatCreditMoney(peakAmt, ccy)} (${peakSingleYearMaturityPct.toFixed(1)}% of debt) matures in ${peakLabel}, exceeding the 45% single-year cliff guardrail.`,
          expectedValue: 45,
          actualValue: peakSingleYearMaturityPct,
          variance: peakSingleYearMaturityPct - 45,
          unit: "PCT",
          refs: parsed.maturities.filter((x) => x.yearLabel === peakLabel).map((x) => x.ref),
        });
      }
    }
  }

  // 5. Synthetic Credit Rating & Incremental Debt Capacity!
  const syntheticRating = computeSyntheticRating(netLevX ?? grossLevX, intCovX, fcfToDebtPct, isDistressedEbitda, hasInvalidNegativeDebt);
  let incrementalDebtCapacity: number | undefined;
  const primaryCapLimit = netLevLimit ?? grossLevLimit;
  if (ebitda !== undefined && ebitda > 0 && primaryCapLimit !== undefined && primaryCapLimit > 0 && !hasInvalidNegativeDebt) {
    const baseDebt = netLevLimit !== undefined ? (computedNetDebt ?? totalDebt ?? 0) : (totalDebt ?? computedNetDebt ?? 0);
    incrementalDebtCapacity = Math.max(0, primaryCapLimit * ebitda - baseDebt);
  }
  if (syntheticRating === "CCC") {
    pushCheck({
      kind: "CREDIT_SYNTHETIC_RATING",
      status: "WARNING",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      category: "Synthetic Rating",
      title: "Distressed Synthetic Credit Profile (CCC Tier)",
      detail: `Implied synthetic credit rating is CCC (Net Lev ${(netLevX ?? grossLevX)?.toFixed(2) ?? "N/M"}×, Int Cov ${intCovX?.toFixed(2) ?? "—"}×), signaling elevated default/restructuring risk.`,
      unit: "RATING",
      refs: [...(m.LTM_EBITDA ? [m.LTM_EBITDA.ref] : []), ...(m.TOTAL_DEBT ? [m.TOTAL_DEBT.ref] : [])],
    });
  }

  // 6. Simultaneous Downside Stress (RT121-07, RT121-17, RT121-25: separate Net vs Gross vs 1L vs IntCov vs FCCR stress checks!)
  let stressedNetLeverageX: number | undefined;
  let stressedGrossLeverageX: number | undefined;
  let stressedInterestCoverageX: number | undefined;
  if (ebitda !== undefined && ebitda > 0 && !hasInvalidNegativeDebt) {
    const stressedEbitda = ebitda * (1 - ebitdaShockPct / 100);
    if (computedNetDebt !== undefined && stressedEbitda > 0) stressedNetLeverageX = computedNetDebt / stressedEbitda;
    if (totalDebt !== undefined && stressedEbitda > 0) stressedGrossLeverageX = totalDebt / stressedEbitda;
    const stressed1LLevX = firstLienDebt !== undefined && stressedEbitda > 0 ? firstLienDebt / stressedEbitda : undefined;

    // RT121-17: Clamp floatFrac to [0, 1]!
    const rawFloatPct = m.FLOATING_DEBT_PCT?.value ?? 100;
    const floatFrac = Math.min(1, Math.max(0, rawFloatPct / 100));
    let stressedInt: number | undefined;
    if (interest !== undefined && totalDebt !== undefined) {
      stressedInt = Math.abs(interest) + Math.max(0, totalDebt) * floatFrac * (rateShockBps / 10_000);
      if (stressedInt > 0 && interest !== 0) stressedInterestCoverageX = stressedEbitda / stressedInt;
    }
    const stressedFccrX =
      stressedInt !== undefined && (stressedInt + Math.abs(mandatoryAmort ?? 0)) > 0
        ? (stressedEbitda - Math.abs(capex ?? 0) - Math.abs(cashTaxes ?? 0)) / (stressedInt + Math.abs(mandatoryAmort ?? 0))
        : undefined;

    const stressBreaches: string[] = [];
    if (netLevLimit !== undefined && stressedNetLeverageX !== undefined && stressedNetLeverageX > netLevLimit && (netLevX ?? 0) <= netLevLimit) {
      stressBreaches.push(`Net Lev ${stressedNetLeverageX.toFixed(2)}× > ${netLevLimit.toFixed(2)}×`);
    }
    if (grossLevLimit !== undefined && stressedGrossLeverageX !== undefined && stressedGrossLeverageX > grossLevLimit && (grossLevX ?? 0) <= grossLevLimit) {
      stressBreaches.push(`Gross Lev ${stressedGrossLeverageX.toFixed(2)}× > ${grossLevLimit.toFixed(2)}×`);
    }
    if (m.MAX_1L_LEV_COV !== undefined && stressed1LLevX !== undefined && stressed1LLevX > m.MAX_1L_LEV_COV.value && (firstLienLevX ?? 0) <= m.MAX_1L_LEV_COV.value) {
      stressBreaches.push(`1L Lev ${stressed1LLevX.toFixed(2)}× > ${m.MAX_1L_LEV_COV.value.toFixed(2)}×`);
    }
    if (minCovLimit !== undefined && stressedInterestCoverageX !== undefined && stressedInterestCoverageX < minCovLimit && (intCovX ?? Infinity) >= minCovLimit) {
      stressBreaches.push(`Int Cov ${stressedInterestCoverageX.toFixed(2)}× < ${minCovLimit.toFixed(2)}×`);
    }
    if (m.MIN_FCCR_COV !== undefined && stressedFccrX !== undefined && stressedFccrX < m.MIN_FCCR_COV.value && (fccrX ?? Infinity) >= m.MIN_FCCR_COV.value) {
      stressBreaches.push(`FCCR ${stressedFccrX.toFixed(2)}× < ${m.MIN_FCCR_COV.value.toFixed(2)}×`);
    }

    if (stressBreaches.length > 0) {
      pushCheck({
        kind: "CREDIT_DOWNSIDE_STRESS",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        category: "Downside Stress",
        title: `Downside Stress (-${ebitdaShockPct}% EBITDA / +${rateShockBps} bps) Breaches Covenant`,
        detail: `Under -${ebitdaShockPct}% EBITDA & +${rateShockBps} bps shock, borrower breaches maintenance covenants: ${stressBreaches.join("; ")}.`,
        expectedValue: netLevLimit ?? grossLevLimit ?? minCovLimit,
        actualValue: stressedNetLeverageX ?? stressedGrossLeverageX ?? stressedInterestCoverageX,
        unit: "MULTIPLE",
        refs: [...(m.LTM_EBITDA ? [m.LTM_EBITDA.ref] : []), ...(m.TOTAL_DEBT ? [m.TOTAL_DEBT.ref] : [])],
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CreditRatingCapacityReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let penalty = 0;
  for (const c of checks) {
    if (c.status === "FAIL") penalty += c.severity === "CRITICAL" ? 20 : 12;
    else if (c.status === "WARNING") penalty += c.severity === "HIGH" ? 10 : 6;
  }
  const creditScore = checks.length === 0 ? 0 : Math.max(0, Math.round(100 - penalty));

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency: ccy,
      ltmEbitda: ebitda,
      totalDebt,
      firstLienDebt,
      cash,
      netDebt: computedNetDebt,
      interestExpense: interest,
      capex,
      grossLeverageX: grossLevX,
      netLeverageX: netLevX,
      firstLienLeverageX: firstLienLevX,
      firstLienNetLeverageX: firstLienNetLevX,
      interestCoverageX: intCovX,
      fccrX,
      fcfToDebtPct,
      syntheticRating,
      incrementalDebtCapacity,
      nearTermMaturityPct,
      peakSingleYearMaturityPct,
      ebitdaShockPct,
      rateShockBps,
      stressedNetLeverageX,
      stressedGrossLeverageX,
      stressedInterestCoverageX,
      creditScore,
      creditGrade: checks.length === 0 ? "N/A" : scoreToCreditGrade(creditScore),
    },
    covenants,
    maturities: maturityBuckets,
    checks,
    warnings,
  };
}

export function renderCreditRatingCapacityMarkdown(
  report: CreditRatingCapacityReport,
  engagement?: EngagementMetadata,
): string {
  const escMd = (v: unknown): string =>
    String(v ?? "")
      .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/([|[\]`*_~#])/g, "\\$1")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .trim();

  const m = report.metrics;
  const rawCcy = m.currency || "USD";
  const fmt = (v: number | undefined, u: CreditAuditCheck["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "RATING") return m.syntheticRating;
    return `${sgn}${formatCreditMoney(v, c)}`;
  };

  const lines: string[] = [
    "# Crossfoot Institutional Credit Rating, Debt Capacity & Covenant Headroom Audit Memo",
    "",
    `- **Borrower / Deal:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period / Facility:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **Credit Audit Score:** **${m.creditScore}/100 (Grade ${m.creditGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    `- **Synthetic Rating:** **${m.syntheticRating}** · **Net Leverage:** ${m.netLeverageX !== undefined && Number.isFinite(m.netLeverageX) ? `${m.netLeverageX.toFixed(2)}×` : "—"} · **Interest Coverage:** ${m.interestCoverageX !== undefined && Number.isFinite(m.interestCoverageX) ? `${m.interestCoverageX.toFixed(2)}×` : "—"} · **Incremental Capacity:** ${m.incrementalDebtCapacity !== undefined && Number.isFinite(m.incrementalDebtCapacity) ? escMd(formatCreditMoney(m.incrementalDebtCapacity, rawCcy)) : "—"}`,
    "",
    "## Credit Ratio, Covenant Headroom & Maturity Wall Checks",
    "| ID | Category | Check | Expected | Actual | Variance | Status | Detail |",
    "| --- | --- | --- | ---: | ---: | ---: | :---: | --- |",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.category)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency || rawCcy, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency || rawCcy, false))} | ${escMd(fmt(c.variance, c.unit, c.currency || rawCcy, true))} | **${c.status}** | ${escMd(c.detail)} |`,
    );
  }
  if (report.maturities.length > 0) {
    lines.push(
      "",
      "## Scheduled Debt Maturity Wall",
      "| Maturity Year | Principal Due | % of Total Debt |",
      "| --- | ---: | ---: |",
    );
    for (const mb of report.maturities) {
      lines.push(`| ${escMd(mb.yearLabel)} | ${escMd(formatCreditMoney(mb.amount, rawCcy))} | ${Number.isFinite(mb.sharePct) ? `${mb.sharePct.toFixed(1)}%` : "—"} |`);
    }
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Warnings");
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n");
}
