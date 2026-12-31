/**
 * Crossfoot v12.8.0 — 1,410 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #6: Institutional Public Trading Comps, Precedent M&A Transactions &
 * Football-Field Valuation Matrix Audit Engine
 *
 * Hardened against Round 118 Independent Staff Red-Team Audit (RT118-01 .. RT118-25):
 *  1. COMPS_EV_BRIDGE             — Per-Peer EV === Market Cap + Debt (+ Lease Liab) + Preferred + NCI − Cash (or Mkt Cap + Net Debt + Pref + NCI)
 *  2. COMPS_MULTIPLE_PROOF        — Multi-Horizon-Matched (LTM/NTM/FY25E/FY26E) EV/Rev, EV/EBITDA, EV/EBIT & P/E (both MC/NI & Price/EPS) Proofs
 *  3. COMPS_SUMMARY_STATS         — Independent Re-Computation of Peer Mean, Median, Q1 (25th) & Q3 (75th) per Horizon (excluding NM / negative / distressed!)
 *  4. COMPS_OUTLIER_WATCH         — Flags High (>2.5× Median) & Low Outliers, Negative/Zero-Denominator Multiples, & Distressed Double-Negative Multiples
 *  5. COMPS_PRECEDENT_PREMIUM     — Precedent M&A Takeover / Control Premium % === (Offer − Unaffected) ÷ Unaffected (header-aware % normalization)
 *  6. COMPS_FOOTBALL_FIELD_RANGE  — Football-Field Valuation Matrix: strict Low <= High, Midpoint === (Low+High)/2, & per-table unit/currency/scale isolation
 *  7. COMPS_EVAL_ERROR            — Scans ALL columns & ALL rows (including Target/Total/Summary!) for #REF!/#DIV/0!/NaN/Infinity + STALE_CACHE warning
 *  + Full Native PDF Table Extraction (`parseCompsPdf`) alongside Excel/CSV (`parseCompsWorkbook`)!
 */

import { KNOWN_FX_CURRENCIES } from "./fx.ts";
import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type CompsCheckKind =
  | "COMPS_EV_BRIDGE"
  | "COMPS_MULTIPLE_PROOF"
  | "COMPS_SUMMARY_STATS"
  | "COMPS_OUTLIER_WATCH"
  | "COMPS_PRECEDENT_PREMIUM"
  | "COMPS_FOOTBALL_FIELD_RANGE"
  | "COMPS_EVAL_ERROR";

export interface CompsAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface CompsAuditCheck {
  id: string;
  kind: CompsCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sheetName: string;
  entityName: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "MULTIPLE" | "PCT" | "PRICE";
  currency: string;
  refs: CompsAuditRef[];
}

export interface CompsPeerSnapshot {
  sheetName: string;
  currency: string;
  name: string;
  ticker?: string;
  isPrecedent?: boolean;
  sharePrice?: number;
  unaffectedPrice?: number;
  offerPrice?: number;
  controlPremiumPct?: number;
  marketCap?: number;
  totalDebt?: number;
  netDebt?: number;
  leaseLiabilities?: number;
  preferredStock?: number;
  minorityInterest?: number;
  cash?: number;
  enterpriseValue?: number;
  revenue?: number;
  ebitda?: number;
  ebit?: number;
  netIncome?: number;
  eps?: number;
  evToRev?: number;
  evToEbitda?: number;
  evToEbit?: number;
  peRatio?: number;
}

export interface CompsFootballFieldBar {
  sheetName: string;
  currency: string;
  methodology: string;
  low: number;
  midpoint?: number;
  high: number;
  unit: "MONEY" | "PRICE" | "MULTIPLE";
}

export interface CompsAuditMetrics {
  currency: string;
  peerCount: number;
  precedentCount: number;
  footballFieldCount: number;
  /** Strictly Public Trading Comps (minority basis — NEVER blended with Precedent M&A control multiples!) */
  medianEvToRev?: number;
  meanEvToRev?: number;
  medianEvToEbitda?: number;
  meanEvToEbitda?: number;
  medianEvToEbit?: number;
  meanEvToEbit?: number;
  medianPe?: number;
  meanPe?: number;
  /** Separate Precedent M&A Transaction medians (control basis!) */
  precedentMedianEvToEbitda?: number;
  precedentMedianEvToRev?: number;
  medianControlPremiumPct?: number;
  compsScore: number; // 0..100
  compsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface CompsFootballFieldReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CompsAuditMetrics;
  peers: CompsPeerSnapshot[];
  footballField: CompsFootballFieldBar[];
  checks: CompsAuditCheck[];
  warnings: string[];
}

export interface CompsAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface CompsAuditOptions {
  currency?: string;
  materiality?: number;
}

type CompsColRole =
  | "SHARE_PRICE"
  | "UNAFFECTED_PRICE"
  | "OFFER_PRICE"
  | "CONTROL_PREMIUM"
  | "MARKET_CAP"
  | "TOTAL_DEBT"
  | "NET_DEBT"
  | "LEASE_LIABILITIES"
  | "PREFERRED_STOCK"
  | "MINORITY_INTEREST"
  | "CASH"
  | "ENTERPRISE_VALUE"
  | "REVENUE"
  | "EBITDA"
  | "EBIT"
  | "NET_INCOME"
  | "EPS"
  | "EV_REV"
  | "EV_EBITDA"
  | "EV_EBIT"
  | "PE_RATIO"
  | "FF_LOW"
  | "FF_MID"
  | "FF_HIGH";

type SummaryStatKind = "MEAN" | "MEDIAN" | "P25" | "P75";

const MULTIPLE_ROLES = new Set<CompsColRole>(["EV_REV", "EV_EBITDA", "EV_EBIT", "PE_RATIO"]);
const PCT_ROLES = new Set<CompsColRole>(["CONTROL_PREMIUM"]);
const MONEY_ROLES = new Set<CompsColRole>([
  "MARKET_CAP",
  "TOTAL_DEBT",
  "NET_DEBT",
  "LEASE_LIABILITIES",
  "PREFERRED_STOCK",
  "MINORITY_INTEREST",
  "CASH",
  "ENTERPRISE_VALUE",
  "REVENUE",
  "EBITDA",
  "EBIT",
  "NET_INCOME",
]);

function ccySymbol(ccy: string): string {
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
  if (c === "NZD") return "NZ$";
  if (c === "HKD") return "HK$";
  if (c === "BRL") return "R$";
  return `${c} `;
}

export function formatCompsMoney(val: number, ccy = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = ccySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

export function formatCompsPrice(val: number, ccy = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = ccySymbol(ccy);
  const sign = val < 0 ? "-" : "";
  return `${sign}${sym}${Math.abs(val).toFixed(2)}`;
}

// RT118-17: Support ALL 21 KNOWN_FX_CURRENCIES + major currency symbols!
function detectCurrency(text: string): string | undefined {
  if (/\bus\$|\busd\b/i.test(text)) return "USD";
  if (/\bc\$|\bcad\b/i.test(text)) return "CAD";
  if (/\ba\$|\baud\b/i.test(text)) return "AUD";
  if (/\bnz\$|\bnzd\b/i.test(text)) return "NZD";
  if (/\bs\$|\bsgd\b/i.test(text)) return "SGD";
  if (/\bhk\$|\bhkd\b/i.test(text)) return "HKD";
  if (/\br\$|\bbrl\b/i.test(text)) return "BRL";
  if (/\bmx\$|\bmxn\b/i.test(text)) return "MXN";
  if (/\beur\b|€/i.test(text)) return "EUR";
  if (/\bgbp\b|£/i.test(text)) return "GBP";
  if (/\bchf\b/i.test(text)) return "CHF";
  if (/\binr\b|₹/i.test(text)) return "INR";
  if (/\bkrw\b|₩/i.test(text)) return "KRW";
  if (/\bcny\b|\brmb\b|cn¥/i.test(text)) return "CNY";
  if (/\bjpy\b|¥/i.test(text)) return "JPY";
  for (const iso of KNOWN_FX_CURRENCIES) {
    if (new RegExp(`\\b${iso}\\b`, "i").test(text)) return iso;
  }
  if (/(?:^|[\s(+-])\$(?=\s*(?:in\b|millions?|billions?|trillions?|thousands?|mm\b|mn\b|bn\b|tn\b|m\b|b\b|k\b|\d|\/sh))/i.test(text)) return "USD";
  return undefined;
}

// RT118-07: Never match "in M&A" / "in B&B" / "in K-12"; strip all `per share` clauses (even outside parens); support T/TN/trillion!
function detectScale(text: string): number | undefined {
  const ccyPat = "(?:[$€£¥₹₩]|us\\$|c\\$|a\\$|s\\$|nz\\$|hk\\$|r\\$|usd|eur|gbp|cad|aud|chf|jpy|krw|cny|rmb|inr|hkd|sgd|nzd|sek|nok|dkk|mxn|brl|zar|pln|twd)";
  const matchUnit = (cl: string): number | undefined => {
    if (new RegExp(`\\b(?:trillions?|tn)\\b|${ccyPat}\\s*t\\b(?!\\s*[&\\-])|\\btn?\\s*${ccyPat}`, "i").test(cl)) return 1e12;
    if (new RegExp(`\\b(?:billions?|bn)\\b|${ccyPat}\\s*b\\b(?!\\s*[&\\-])|\\bbn\\s*${ccyPat}`, "i").test(cl)) return 1e9;
    if (new RegExp(`\\b(?:millions?|mm|mn)\\b|${ccyPat}\\s*m\\b(?!\\s*[&\\-])|\\b(?:mm|mn)\\s*${ccyPat}`, "i").test(cl)) return 1e6;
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
  const cleaned = text
    .replace(/\b(?:except\s+)?[^;,)\n]*\bper\s+share\b[^;,)\n]*/gi, "")
    .replace(/\bm\s*&\s*a\b/gi, "merger");
  if (new RegExp(`\\bin\\s+${ccyPat}?\\s*(?:trillions?|tn)\\b|${ccyPat}\\s*(?:trillions?|tn)\\b`, "i").test(cleaned)) return 1e12;
  if (new RegExp(`\\bin\\s+${ccyPat}?\\s*(?:billions?|bn)\\b|${ccyPat}\\s*(?:billions?|bn)\\b`, "i").test(cleaned)) return 1e9;
  if (new RegExp(`\\bin\\s+${ccyPat}?\\s*(?:millions?|mm|mn)\\b|${ccyPat}\\s*(?:millions?|mm|mn)\\b`, "i").test(cleaned)) return 1e6;
  if (new RegExp(`\\bin\\s+${ccyPat}?\\s*(?:thousands?|000s?)\\b|${ccyPat}\\s*(?:thousands?|000s?)\\b`, "i").test(cleaned)) return 1e3;
  return undefined;
}

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

function isNmToken(raw: string): boolean {
  return /^\s*(?:n\.?m\.?f?\.?|n\/?a|—|–|-|\s*)\s*$/i.test(raw);
}

// RT118-02: Extract canonical horizon tag (`LTM`, `NTM`, `FY25E`, `2026E`, `1D`, `30D`, `DEFAULT`) so multi-horizon columns never collide!
function extractHorizon(rawHdr: string): string {
  const low = rawHdr.trim().toLowerCase();
  if (/\b(?:ltm|ttm|trailing)\b/i.test(low)) return "LTM";
  if (/\b(?:ntm|fwd|forward)\b/i.test(low)) return "NTM";
  const fyMatch = low.match(/\b(?:fy|cy)?\s*(20\d{2}|\d{2})\s*(e|a|p)?\b/i);
  if (fyMatch) {
    const yr = fyMatch[1]!.length === 2 ? `20${fyMatch[1]}` : fyMatch[1]!;
    return `FY${yr}${(fyMatch[2] ?? "").toUpperCase()}`;
  }
  const dayMatch = low.match(/\b(\d{1,2})\s*-?\s*d(?:ay)?\b/i);
  if (dayMatch) return `${dayMatch[1]}D`;
  if (/\bvwap\b/i.test(low)) return "VWAP";
  return "DEFAULT";
}

// RT118-08: Tightened column header classifier eliminating 3-statement/scenario/52-week FPs and adding real IB headers!
function classifyColHeader(rawHdr: string): CompsColRole | null {
  const low = rawHdr.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 90) return null;

  const horPat = "(?:(?:ltm|ttm|ntm|fwd|forward|trailing|cy\\d{2,4}e?|fy\\d{2,4}e?|20\\d{2}e?)\\s+)?";

  // 1. Valuation Multiples FIRST
  if (new RegExp(`\\b(?:t?ev|enterprise\\s+value)\\s*\\/\\s*${horPat}(?:rev(?:enue)?s?|sales)\\b`, "i").test(low)) return "EV_REV";
  if (new RegExp(`\\b(?:t?ev|enterprise\\s+value)\\s*\\/\\s*${horPat}(?:adj\\.?\\s+)?ebitda\\b`, "i").test(low)) return "EV_EBITDA";
  if (new RegExp(`\\b(?:t?ev|enterprise\\s+value)\\s*\\/\\s*${horPat}(?:adj\\.?\\s+)?ebit\\b`, "i").test(low) && !/ebitda/i.test(low)) return "EV_EBIT";
  if (
    new RegExp(`^\\s*${horPat}p\\s*\\/\\s*e(?:\\s+ratio|\\s*\\([^)]*\\)|\\s+(?:ltm|ntm|fwd|cy\\d{2,4}e?|fy\\d{2,4}e?|20\\d{2}e?))?\\s*$`, "i").test(low) ||
    /\bprice\s*\/\s*earnings\b/i.test(low)
  ) {
    return "PE_RATIO";
  }

  // 2. Football-Field Range Headers (RT118-08: exclude 52-week, scenario cases, growth, high-yield, mid-year!)
  const ffNoise = /\b(?:52\s*-?\s*w(?:eek|k)?|case|scenario|growth|yield|year|grade|tier|risk|beta|wacc|rate)\b/i;
  if (!ffNoise.test(low)) {
    if (/^\s*(?:implied\s+)?low(?:er)?(?:\s+(?:ev|value|price|share\s+price|valuation|multiple|end|bound|range))?(?:\s*\([^)]*\))?\s*$/i.test(low)) return "FF_LOW";
    if (/^\s*(?:implied\s+)?mid(?:point)?(?:\s+(?:ev|value|price|share\s+price|valuation|multiple|range))?(?:\s*\([^)]*\))?\s*$/i.test(low)) return "FF_MID";
    if (/^\s*(?:implied\s+)?high(?:er)?(?:\s+(?:ev|value|price|share\s+price|valuation|multiple|end|bound|range))?(?:\s*\([^)]*\))?\s*$/i.test(low)) return "FF_HIGH";
  }

  // 3. Precedent M&A Deal Prices & Control Premium (RT118-08: add Implied Premium, Premium to Unaffected, VWAP Premium!)
  if (/\b(?:unaffected|pre-?announcement|prior)\s+(?:share\s+)?price\b/i.test(low)) return "UNAFFECTED_PRICE";
  if (/\b(?:offer|deal|acquisition|takeout)\s+(?:share\s+)?price\b/i.test(low)) return "OFFER_PRICE";
  if (
    /\b(?:control|takeover|offer|deal|acquisition|implied|vwap|1-?day|30-?day)\s+premium\b/i.test(low) ||
    /\bpremium\s+to\s+(?:unaffected|vwap|close|prior)\b/i.test(low) ||
    /^\s*premium\s*(?:\(%\)|%)?\s*$/i.test(low)
  ) {
    return "CONTROL_PREMIUM";
  }

  // 4. Per-share price & EPS (RT118-08: support Price (€), Price (£), Price ($/sh))
  if (
    /^\s*(?:share|stock|closing|current)?\s*price(?:\s*\([^)]*\))?\s*$/i.test(low) &&
    !/unaffected|offer|deal|target|low|high|mid/i.test(low)
  ) {
    return "SHARE_PRICE";
  }
  if (new RegExp(`^\\s*${horPat}(?:diluted\\s+|adj\\.?\\s+)?eps(?:\\s*\\([^)]*\\))?\\s*$`, "i").test(low)) return "EPS";

  // 5. Reject ratio/growth/rate/per-share noise before financial money columns!
  const finNoise = /\b(?:margin|growth|cagr|yoy|qoq|%|pct|percent|per\s+share|\/\s*sh|\/\s*share|multiple|cost\s+of|issuance|repayment|paydown|interest|tax(?:es)?|conversion|restricted|minimum|flow|service|leverage)\b/i;
  if (finNoise.test(low)) return null;

  // 6. EV Bridge & Financials
  if (/\b(?:market\s+cap(?:italization)?|mkt\.?\s*cap|equity\s+value)\b/i.test(low)) return "MARKET_CAP";
  if (/\bnet\s+debt\b/i.test(low)) return "NET_DEBT";
  if (/\blease\s+liabilit(?:y|ies)\b/i.test(low)) return "LEASE_LIABILITIES";
  if (/^\s*(?:total\s+|gross\s+)?debt(?:\s*\([^)]*\))?\s*$/i.test(low)) return "TOTAL_DEBT";
  if (/\bpreferred(?:\s+stock|\s+equity)?\b/i.test(low)) return "PREFERRED_STOCK";
  if (/\b(?:minority\s+interest|non-?controlling\s+interest|\bnci\b)\b/i.test(low)) return "MINORITY_INTEREST";
  if (/^\s*cash(?:\s*(?:&|and)\s*(?:equiv(?:alents)?|sti|marketable\s+sec(?:urities)?))?(?:\s*\([^)]*\))?\s*$/i.test(low)) return "CASH";
  if (/\b(?:(?:transaction|implied|total)\s+)?(?:enterprise\s+value|\bt?ev\b)\b/i.test(low) && !/\//.test(low)) return "ENTERPRISE_VALUE";
  if (new RegExp(`^\\s*(?:total\\s+)?${horPat}(?:rev(?:enue)?s?|sales)(?:\\s*\\([^)]*\\))?\\s*$`, "i").test(low)) return "REVENUE";
  if (new RegExp(`^\\s*${horPat}(?:adj\\.?\\s+)?ebitda(?:\\s*\\([^)]*\\))?\\s*$`, "i").test(low)) return "EBITDA";
  if (new RegExp(`^\\s*${horPat}(?:adj\\.?\\s+)?ebit(?:\\s*\\([^)]*\\))?\\s*$`, "i").test(low) && !/ebitda/i.test(low)) return "EBIT";
  if (new RegExp(`^\\s*${horPat}(?:adj\\.?\\s+)?net\\s+income(?:\\s*\\([^)]*\\))?\\s*$`, "i").test(low)) return "NET_INCOME";

  return null;
}

// RT118-15: Support standalone Q1/Q3, 25th/75th, Peer Group Average; exclude "(excl. outliers)" adjusted summaries!
function classifySummaryRow(rawLabel: string): SummaryStatKind | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (/\b(?:excl(?:uding)?\.?|ex-?)\s*outlier/i.test(low)) return null;
  if (/^(?:peer\s+(?:group\s+)?|comps?\s+|transaction\s+)?(?:mean|average|avg\.?)\b/i.test(low)) return "MEAN";
  if (/^(?:peer\s+(?:group\s+)?|comps?\s+|transaction\s+)?median\b/i.test(low)) return "MEDIAN";
  if (/^(?:25th(?:\s+percentile)?|1st\s+quartile|lower\s+quartile|q1(?:\s+percentile)?|p25)\b/i.test(low)) return "P25";
  if (/^(?:75th(?:\s+percentile)?|3rd\s+quartile|upper\s+quartile|q3(?:\s+percentile)?|p75)\b/i.test(low)) return "P75";
  return null;
}

function isIgnorableCompsRow(rawLabel: string): boolean {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  return /^(?:high|low|max(?:imum)?|min(?:imum)?|total|subtotal|source|notes?|memo|selected\s+range|target|subject\s+company)\b/i.test(low) || /\b(?:excl(?:uding)?\.?|ex-?)\s*outlier/i.test(low);
}

// RT118-25: Add T/TN trillion suffix and only strip `%` on PCT_ROLES and `x`/`×` on MULTIPLE_ROLES!
function parseCompsToken(raw: string, role: CompsColRole, euLocale = false): { value: number; hasInlineMult: boolean; isPct: boolean } | null {
  if (isNmToken(raw) || isErrorToken(raw)) return null;
  const s0 = raw.trim();
  const isPct = s0.endsWith("%");
  const hasX = /[x×]\s*$/i.test(s0);
  if (MONEY_ROLES.has(role) && (isPct || hasX)) return null;
  let s = s0;
  if (PCT_ROLES.has(role) && isPct) s = s.replace(/%$/, "").trim();
  else if ((MULTIPLE_ROLES.has(role) || role === "FF_LOW" || role === "FF_MID" || role === "FF_HIGH") && hasX) s = s.replace(/[x×]\s*$/i, "").trim();
  const ccyRe = /^(?:US\$|C\$|A\$|S\$|NZ\$|HK\$|R\$|MX\$|CN¥|CHF|EUR|GBP|JPY|INR|KRW|CNY|RMB|CAD|AUD|SGD|NZD|USD|[$€£¥₹₩])\s*/i;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) { neg = true; s = s.slice(1, -1).trim(); }
  s = s.replace(ccyRe, "");
  if (s.startsWith("-")) { neg = !neg; s = s.slice(1).trim(); }
  else if (s.startsWith("+")) s = s.slice(1).trim();
  s = s.replace(ccyRe, "");
  let mult = 1;
  let hasInlineMult = false;
  if (MONEY_ROLES.has(role) || role === "FF_LOW" || role === "FF_MID" || role === "FF_HIGH") {
    const mMatch = s.match(/^([0-9.,\s]+)\s*(tn|t|bn|b|mm|mn|m|k)\b$/i);
    if (mMatch) {
      s = mMatch[1]!.trim();
      const u = mMatch[2]!.toLowerCase();
      hasInlineMult = true;
      if (u === "t" || u === "tn") mult = 1e12;
      else if (u === "b" || u === "bn") mult = 1e9;
      else if (u === "m" || u === "mm" || u === "mn") mult = 1e6;
      else if (u === "k") mult = 1e3;
    }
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
  return { value: (neg ? -1 : 1) * num * mult, hasInlineMult, isPct };
}

function excelPercentileInc(sorted: number[], k: number): number {
  const n = sorted.length;
  if (n === 0) return Number.NaN;
  if (n === 1) return sorted[0]!;
  const pos = k * (n - 1);
  const lo = Math.floor(pos);
  const hi = Math.ceil(pos);
  const frac = pos - lo;
  return sorted[lo]! + frac * (sorted[hi]! - sorted[lo]!);
}

interface ColInfo {
  colIdx: number;
  role: CompsColRole;
  horizon: string;
  key: string; // `${role}@${horizon}`
  headerText: string;
  headerHasPct: boolean;
  scale: number;
}

interface ParsedCellVal {
  value: number;
  rawNumeric?: number;
  explicitPct?: boolean;
  headerHasPct?: boolean;
  ref: CompsAuditRef;
}

interface ParsedPeerRow {
  sheetName: string;
  name: string;
  ticker?: string;
  isPrecedent: boolean;
  values: Map<string, ParsedCellVal>; // keyed by `${role}@${horizon}`
}

interface ParsedSummaryRow {
  sheetName: string;
  stat: SummaryStatKind;
  values: Map<string, ParsedCellVal>;
}

interface ParsedFootballRow {
  sheetName: string;
  methodology: string;
  unit: "MONEY" | "PRICE" | "MULTIPLE";
  low?: { value: number; ref: CompsAuditRef };
  mid?: { value: number; ref: CompsAuditRef };
  high?: { value: number; ref: CompsAuditRef };
}

interface ParsedCompsTable {
  sheetName: string;
  currency: string;
  moneyScale: number;
  isPrecedent: boolean;
  colInfos: ColInfo[];
  peers: ParsedPeerRow[];
  summaries: ParsedSummaryRow[];
  footballField: ParsedFootballRow[];
  formulaErrors: Array<{ entity: string; colLabel: string; raw: string; ref: CompsAuditRef }>;
  staleCacheWarnings: string[];
}

interface ParsedCompsBundle {
  currency: string;
  moneyScale: number;
  tables: ParsedCompsTable[];
  warnings: string[];
}

function normalizeControlPremiumPct(
  entry: ParsedCellVal,
  expectedPremPct?: number,
  colValuesInUnitInterval = false,
): number {
  if (entry.explicitPct) return entry.value;
  const raw = entry.rawNumeric ?? entry.value;
  if (expectedPremPct !== undefined) {
    const asPct = raw;
    const asDec = raw * 100;
    return Math.abs(asDec - expectedPremPct) < Math.abs(asPct - expectedPremPct) ? asDec : asPct;
  }
  if (colValuesInUnitInterval && Math.abs(raw) < 1 && raw !== 0) return raw * 100;
  if (!entry.headerHasPct && Math.abs(raw) < 1 && raw !== 0) return raw * 100;
  return raw;
}

function parseCompsWorkbook(wb: XlsxWorkbookModel, overrideCcy?: string): ParsedCompsBundle | null {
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

  const tables: ParsedCompsTable[] = [];
  const warnings: string[] = [];
  let globalCcy = overrideCcy?.toUpperCase();
  let globalScale = 1;

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<number, Map<number, CellSnap>>();
    let maxRow = 0;
    let maxCol = 0;
    let euHits = 0;
    let usHits = 0;
    const sheetTitleText = sheet.name.replace(/[_-]+/g, " ");

    for (const [addr, cell] of sheet.cells.entries()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      const isErr = cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR";
      const rv = isErr ? undefined : (cell.evaluatedValue ?? cell.cachedValue);
      // RT118-21: Record NaN/Infinity evaluated values as explicit formula errors instead of dropping them!
      const isNonFiniteNum = typeof rv === "number" && !Number.isFinite(rv);
      const raw = rv === null || rv === undefined ? "" : String(rv);
      if (raw && !isNonFiniteNum) {
        const tr = raw.trim().replace(/^[($€£¥₹+-]+|[)]+$/g, "").trim();
        if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(tr)) euHits++;
        else if (/^\d{1,3}(?:,\d{3})+\.\d+$/.test(tr) || /^\d{1,3}(?:,\d{3})+$/.test(tr)) usHits++;
      }
      if (!grid.has(cell.row)) grid.set(cell.row, new Map());
      grid.get(cell.row)!.set(cell.col, {
        raw,
        num: typeof rv === "number" && Number.isFinite(rv) ? rv : undefined,
        inlineSuffixScaled: Boolean(cell.inlineSuffixScaled),
        isPctFmt: Boolean(cell.isPercentFmt),
        addr,
        err: isErr || isNonFiniteNum || isErrorToken(raw),
        errRaw: isNonFiniteNum ? "#NUM!" : (raw || "#ERR!"),
        staleCache: cell.staleCheckStatus === "STALE_CACHE",
      });
    }

    const isEu = euHits > usHits && euHits >= 2;

    // Discover all header rows on this sheet (RT118-02 + RT118-03 + RT118-11 + RT118-16)
    const headerRows: Array<{
      row: number;
      nameCol?: number;
      tickerCol?: number;
      firstRoleCol: number;
      colInfos: ColInfo[];
      isFootball: boolean;
      isPrecedent: boolean;
      localBanner: string;
      tableScale: number;
      tableCcy: string;
    }> = [];

    for (let r = 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const seenKeys = new Set<string>();
      const colInfos: ColInfo[] = [];
      let firstRoleCol = Infinity;
      let nameCol: number | undefined;
      let tickerCol: number | undefined;

      // Local banner: immediate 1..3 text-only rows directly above row `r` (RT118-11!)
      const prevHdrRow = headerRows.length > 0 ? headerRows[headerRows.length - 1]!.row : 0;
      const localTexts: string[] = [];
      for (let br = Math.max(1, prevHdrRow + 1, r - 3); br < r; br++) {
        const brm = grid.get(br);
        if (!brm) continue;
        // Only treat row as banner if it has text and no numeric data cells
        let hasNum = false;
        const rowStrs: string[] = [];
        for (const c of brm.values()) {
          if (c.num !== undefined) { hasNum = true; break; }
          if (c.raw.trim()) rowStrs.push(c.raw.trim());
        }
        if (!hasNum && rowStrs.length > 0) localTexts.push(rowStrs.join(" "));
      }
      const localBanner = `${localTexts.length > 0 ? localTexts.join(" ") : sheetTitleText} ${sheetTitleText}`;
      const tableScale = detectScale(localTexts.join(" ")) ?? detectScale(sheetTitleText) ?? 1;
      const tableCcy = (overrideCcy || detectCurrency(localTexts.join(" ")) || detectCurrency(sheetTitleText) || "USD").toUpperCase();

      for (let c = 1; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell || !cell.raw.trim() || cell.num !== undefined) continue;
        const hdrStr = cell.raw.trim();
        const role = classifyColHeader(hdrStr);
        if (role) {
          const horizon = MULTIPLE_ROLES.has(role) || role === "REVENUE" || role === "EBITDA" || role === "EBIT" || role === "NET_INCOME" || role === "EPS" || role === "CONTROL_PREMIUM"
            ? extractHorizon(hdrStr)
            : "DEFAULT";
          const key = `${role}@${horizon}`;
          if (!seenKeys.has(key)) {
            seenKeys.add(key);
            colInfos.push({
              colIdx: c,
              role,
              horizon,
              key,
              headerText: hdrStr,
              headerHasPct: /%|\bpct\b|\bpercent/i.test(hdrStr),
              scale: detectScale(hdrStr) ?? tableScale,
            });
            if (c < firstRoleCol) firstRoleCol = c;
          }
        } else {
          if (/^\s*(?:company|peer|target|acquirer|deal|transaction|entity|methodology|valuation\s+method(?:ology)?|name)\b/i.test(hdrStr)) {
            nameCol = c;
          } else if (/^\s*(?:ticker|symbol)\b/i.test(hdrStr)) {
            tickerCol = c;
          }
        }
      }

      const rolesSet = new Set(colInfos.map((ci) => ci.role));
      const hasFfCols = rolesSet.has("FF_LOW") && rolesSet.has("FF_HIGH");
      // RT118-08: Require genuine comps signature (at least 1 multiple, OR control premium, OR EV + Market Cap!) — rejects 3-statement Rev+Debt+EV tables!
      const hasCompsSignature =
        [...rolesSet].some((ro) => MULTIPLE_ROLES.has(ro)) ||
        rolesSet.has("CONTROL_PREMIUM") ||
        (rolesSet.has("ENTERPRISE_VALUE") && rolesSet.has("MARKET_CAP"));

      if (hasFfCols || (colInfos.length >= 2 && hasCompsSignature)) {
        const hdrRowText = [...rm.values()].map((v) => v.raw).join(" ");
        // RT118-03: If FF_LOW + FF_HIGH are present and there are no multi-peer comps columns (or title/header indicates Football Field / Methodology), treat as Football Field even if Implied EV is also present!
        const isFootball =
          hasFfCols &&
          (!rolesSet.has("MARKET_CAP") && !rolesSet.has("TOTAL_DEBT") && !rolesSet.has("EV_EBITDA") && !rolesSet.has("EV_REV"));
        const isPrecedent =
          !isFootball &&
          (rolesSet.has("OFFER_PRICE") ||
            rolesSet.has("UNAFFECTED_PRICE") ||
            rolesSet.has("CONTROL_PREMIUM") ||
            /\b(?:precedent\s+(?:m&a|transactions?)|deal\s+comps)\b/i.test(localTexts.join(" ") || sheetTitleText) ||
            /\b(?:target|acquirer)\b/i.test(hdrRowText));
        headerRows.push({
          row: r,
          nameCol,
          tickerCol,
          firstRoleCol,
          colInfos,
          isFootball,
          isPrecedent,
          localBanner: localTexts.join(" ") || sheetTitleText,
          tableScale,
          tableCcy,
        });
      }
    }

    if (headerRows.length === 0) continue;

    for (let hIdx = 0; hIdx < headerRows.length; hIdx++) {
      const hdr = headerRows[hIdx]!;
      const endRow = hIdx + 1 < headerRows.length ? headerRows[hIdx + 1]!.row - 1 : maxRow;
      const tbl: ParsedCompsTable = {
        sheetName: sheet.name,
        currency: hdr.tableCcy,
        moneyScale: hdr.tableScale,
        isPrecedent: hdr.isPrecedent,
        colInfos: hdr.colInfos,
        peers: [],
        summaries: [],
        footballField: [],
        formulaErrors: [],
        staleCacheWarnings: [],
      };

      // RT118-03: Derive ffUnit from BOTH localBanner AND hdrText (checking MULTIPLE first, then PRICE, then MONEY)!
      const hdrText = hdr.colInfos.map((v) => v.headerText).join(" ");
      const ffScopeText = `${hdr.localBanner} ${hdrText}`;
      const ffUnit: "MONEY" | "PRICE" | "MULTIPLE" =
        /\b(?:multiple|ev\s*\/|\(x\)|×)\b/i.test(ffScopeText)
          ? "MULTIPLE"
          : /\b(?:per\s+share|share\s+price|\$\/sh|price)\b/i.test(ffScopeText)
            ? "PRICE"
            : "MONEY";

      let sawBlankAfterData = false;
      for (let r = hdr.row + 1; r <= endRow; r++) {
        const rm = grid.get(r);
        if (!rm || rm.size === 0) {
          if (tbl.peers.length > 0 || tbl.footballField.length > 0) sawBlankAfterData = true;
          continue;
        }
        // Stop scanning if a blank row separates a section banner for a non-comps block below
        if (sawBlankAfterData) {
          let hasAnyRoleVal = false;
          for (const ci of hdr.colInfos) {
            const vc = rm.get(ci.colIdx);
            if (vc && (vc.num !== undefined || vc.err || (vc.raw.trim() && !isNmToken(vc.raw)))) { hasAnyRoleVal = true; break; }
          }
          if (!hasAnyRoleVal) break;
        }

        // RT118-16: Prefer explicit Company/Target/Methodology column; else rightmost non-numeric text col before firstRoleCol (skipping Ticker if another exists)!
        let entityName = "";
        let ticker: string | undefined;
        if (hdr.tickerCol !== undefined) {
          const tc = rm.get(hdr.tickerCol);
          if (tc?.raw.trim() && tc.num === undefined && !isErrorToken(tc.raw)) ticker = tc.raw.trim();
        }
        if (hdr.nameCol !== undefined) {
          const nc = rm.get(hdr.nameCol);
          if (nc?.raw.trim() && nc.num === undefined && !isErrorToken(nc.raw)) entityName = nc.raw.trim();
        }
        if (!entityName) {
          for (let lc = hdr.firstRoleCol - 1; lc >= 1; lc--) {
            if (lc === hdr.tickerCol) continue;
            const c = rm.get(lc);
            if (c?.raw.trim() && c.num === undefined && !isErrorToken(c.raw)) {
              entityName = c.raw.trim();
              break;
            }
          }
          if (!entityName && ticker) entityName = ticker;
        }
        if (!entityName) continue;

        // RT118-02 + RT118-09: Scan ALL columns on this row (including Target/Total/Summary & extra columns!) for formula errors & STALE_CACHE BEFORE skipping ignorable rows!
        let numericOrErrHits = 0;
        const headerColMap = new Map<number, string>();
        const hdrRowCells = grid.get(hdr.row);
        if (hdrRowCells) {
          for (const [colIdx, hc] of hdrRowCells.entries()) headerColMap.set(colIdx, hc.raw.trim() || `Col ${colIdx}`);
        }
        for (let c = 1; c <= maxCol; c++) {
          const vc = rm.get(c);
          if (!vc) continue;
          if (vc.err) {
            numericOrErrHits++;
            tbl.formulaErrors.push({
              entity: entityName,
              colLabel: headerColMap.get(c) ?? `Col ${c}`,
              raw: vc.errRaw || vc.raw || "#ERR!",
              ref: { sheet: sheet.name, address: vc.addr, label: `${entityName} — ${headerColMap.get(c) ?? `Col ${c}`}` },
            });
          } else if (vc.staleCache) {
            tbl.staleCacheWarnings.push(`Stale cached formula value at ${sheet.name}!${vc.addr} (${entityName} — ${headerColMap.get(c) ?? `Col ${c}`}); audited recomputed value.`);
          }
        }
        for (const ci of hdr.colInfos) {
          const vc = rm.get(ci.colIdx);
          if (vc && (vc.num !== undefined || (vc.raw.trim() && !isNmToken(vc.raw)))) numericOrErrHits++;
        }
        if (numericOrErrHits === 0) continue;

        if (hdr.isFootball) {
          if (isIgnorableCompsRow(entityName)) continue;
          const ffRow: ParsedFootballRow = { sheetName: sheet.name, methodology: entityName, unit: ffUnit };
          for (const info of hdr.colInfos) {
            if (info.role !== "FF_LOW" && info.role !== "FF_MID" && info.role !== "FF_HIGH") continue;
            const vc = rm.get(info.colIdx);
            if (!vc || vc.err) continue;
            const ref: CompsAuditRef = { sheet: sheet.name, address: vc.addr, label: `${entityName} — ${info.headerText}` };
            const colScale = ffUnit === "MONEY" ? info.scale : 1;
            let val: number | undefined;
            if (vc.num !== undefined) val = vc.inlineSuffixScaled ? vc.num : vc.num * colScale;
            else {
              const pt = parseCompsToken(vc.raw, info.role, isEu);
              if (pt) val = pt.hasInlineMult ? pt.value : pt.value * colScale;
            }
            if (val === undefined || !Number.isFinite(val)) continue;
            if (info.role === "FF_LOW") ffRow.low = { value: val, ref };
            else if (info.role === "FF_MID") ffRow.mid = { value: val, ref };
            else if (info.role === "FF_HIGH") ffRow.high = { value: val, ref };
          }
          if (ffRow.low !== undefined && ffRow.high !== undefined) tbl.footballField.push(ffRow);
          continue;
        }

        const summaryKind = classifySummaryRow(entityName);
        if (!summaryKind && isIgnorableCompsRow(entityName)) continue;

        const rowMap = new Map<string, ParsedCellVal>();
        for (const info of hdr.colInfos) {
          const vc = rm.get(info.colIdx);
          if (!vc || vc.err) continue;
          const ref: CompsAuditRef = { sheet: sheet.name, address: vc.addr, label: `${entityName} — ${info.headerText}` };
          const isMoney = MONEY_ROLES.has(info.role);
          const colScale = isMoney ? info.scale : 1;
          let val: number | undefined;
          let rawNumeric: number | undefined;
          let explicitPct = false;
          if (vc.num !== undefined) {
            rawNumeric = vc.num;
            if (PCT_ROLES.has(info.role)) {
              explicitPct = vc.isPctFmt;
              val = vc.isPctFmt ? vc.num * 100 : vc.num;
            } else {
              val = vc.inlineSuffixScaled ? vc.num : vc.num * colScale;
            }
          } else {
            const pt = parseCompsToken(vc.raw, info.role, isEu);
            if (pt) {
              rawNumeric = pt.value;
              if (PCT_ROLES.has(info.role)) {
                explicitPct = pt.isPct;
                val = pt.value;
              } else {
                val = pt.hasInlineMult ? pt.value : pt.value * colScale;
              }
            }
          }
          if (val !== undefined && Number.isFinite(val)) {
            rowMap.set(info.key, { value: val, rawNumeric, explicitPct, headerHasPct: info.headerHasPct, ref });
          }
        }
        if (rowMap.size === 0) continue;

        if (summaryKind) {
          tbl.summaries.push({ sheetName: sheet.name, stat: summaryKind, values: rowMap });
        } else {
          tbl.peers.push({ sheetName: sheet.name, name: entityName, ticker, isPrecedent: hdr.isPrecedent, values: rowMap });
        }
      }

      if (tbl.peers.length > 0 || tbl.footballField.length > 0 || tbl.formulaErrors.length > 0) {
        tables.push(tbl);
        if (!globalCcy) globalCcy = hdr.tableCcy;
        if (globalScale === 1 && hdr.tableScale > 1) globalScale = hdr.tableScale;
      }
    }
  }

  if (tables.length === 0) return null;
  const distinctCcys = [...new Set(tables.map((t) => t.currency))];
  if (distinctCcys.length > 1) {
    warnings.push(`Multiple currencies detected across comps tables (${distinctCcys.join(", ")}); each table audited in its native currency.`);
  }
  return {
    currency: (globalCcy || "USD").toUpperCase(),
    moneyScale: globalScale,
    tables,
    warnings,
  };
}

/** RT118-10: Native PDF Table Extractor with fixed `bannerScale === 1n` fallback, per-col scale, unified Control Premium & PDF `#REF!` error detection! */
function parseCompsPdf(pdfDoc: PdfExtractionResult, overrideCcy?: string): ParsedCompsBundle | null {
  if (!pdfDoc.tables || pdfDoc.tables.length === 0) return null;
  const tables: ParsedCompsTable[] = [];
  const warnings: string[] = [];
  let globalCcy = overrideCcy?.toUpperCase();
  let globalScale = 1;

  for (const ptbl of pdfDoc.tables) {
    const banner = `${ptbl.title ?? ""} ${ptbl.bannerText ?? ""}`;
    const rawBannerScale = Number(ptbl.bannerScale ?? 1n);
    const tblScale = rawBannerScale > 1 ? rawBannerScale : (detectScale(banner) ?? 1);
    const tblCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();

    const seenKeys = new Set<string>();
    const colInfos: ColInfo[] = [];
    ptbl.headers.forEach((h, idx) => {
      const role = classifyColHeader(h);
      if (role) {
        const horizon = MULTIPLE_ROLES.has(role) || role === "REVENUE" || role === "EBITDA" || role === "EBIT" || role === "NET_INCOME" || role === "EPS" || role === "CONTROL_PREMIUM"
          ? extractHorizon(h)
          : "DEFAULT";
        const key = `${role}@${horizon}`;
        if (!seenKeys.has(key)) {
          seenKeys.add(key);
          colInfos.push({
            colIdx: idx,
            role,
            horizon,
            key,
            headerText: h.trim(),
            headerHasPct: /%|\bpct\b|\bpercent/i.test(h),
            scale: detectScale(h) ?? tblScale,
          });
        }
      }
    });
    const colInfoByIdx = new Map(colInfos.map((ci) => [ci.colIdx, ci]));
    const rolesSet = new Set(colInfos.map((ci) => ci.role));
    const hasFfCols = rolesSet.has("FF_LOW") && rolesSet.has("FF_HIGH");
    const hasCompsSig =
      [...rolesSet].some((ro) => MULTIPLE_ROLES.has(ro)) ||
      rolesSet.has("CONTROL_PREMIUM") ||
      (rolesSet.has("ENTERPRISE_VALUE") && rolesSet.has("MARKET_CAP"));
    if (!hasFfCols && !(colInfos.length >= 2 && hasCompsSig)) continue;

    const isFf = hasFfCols && !rolesSet.has("MARKET_CAP") && !rolesSet.has("TOTAL_DEBT") && !rolesSet.has("EV_EBITDA") && !rolesSet.has("EV_REV");
    const isPrec =
      !isFf &&
      (/\b(?:precedent\s+(?:m&a|transactions?)|deal\s+comps)\b/i.test(banner) ||
        rolesSet.has("CONTROL_PREMIUM") ||
        rolesSet.has("OFFER_PRICE"));
    const ffScopeText = `${banner} ${colInfos.map((c) => c.headerText).join(" ")}`;
    const ffUnit: "MONEY" | "PRICE" | "MULTIPLE" =
      /\b(?:multiple|ev\s*\/|\(x\)|×)\b/i.test(ffScopeText)
        ? "MULTIPLE"
        : /\b(?:per\s+share|share\s+price|\$\/sh|price)\b/i.test(ffScopeText)
          ? "PRICE"
          : "MONEY";

    const tbl: ParsedCompsTable = {
      sheetName: ptbl.title || `PDF p.${ptbl.page}`,
      currency: tblCcy,
      moneyScale: tblScale,
      isPrecedent: isPrec,
      colInfos,
      peers: [],
      summaries: [],
      footballField: [],
      formulaErrors: [],
      staleCacheWarnings: [],
    };

    for (const row of ptbl.rows) {
      const entityName = (row.label ?? "").trim();
      if (!entityName) continue;

      // Scan all cells for printed Excel error tokens (#REF!, #DIV/0!, etc.) before skipping ignorable rows!
      for (const cell of row.cells) {
        if (isErrorToken(cell.rawText)) {
          const info = colInfoByIdx.get(cell.colIndex);
          tbl.formulaErrors.push({
            entity: entityName,
            colLabel: info?.headerText ?? `Col ${cell.colIndex + 1}`,
            raw: cell.rawText.trim(),
            ref: { sheet: `PDF p.${cell.page}`, address: `R${cell.rowIndex + 1}C${cell.colIndex + 1}`, label: `${entityName} — ${info?.headerText ?? `Col ${cell.colIndex + 1}`}` },
          });
        }
      }

      const summaryKind = classifySummaryRow(entityName);
      if (!isFf && !summaryKind && isIgnorableCompsRow(entityName)) continue;

      if (isFf) {
        if (isIgnorableCompsRow(entityName)) continue;
        const ffRow: ParsedFootballRow = { sheetName: tbl.sheetName, methodology: entityName, unit: ffUnit };
        for (const cell of row.cells) {
          const info = colInfoByIdx.get(cell.colIndex);
          if (!info || isErrorToken(cell.rawText)) continue;
          let val = ffUnit === "MONEY" ? Number(cell.parsed.valueMicro) / 1e6 : Number(cell.parsed.displayedValueMicro) / 1e6;
          if (ffUnit === "MONEY" && cell.appliedScale === 1n && info.scale > 1 && cell.scaleSource === "none") val *= info.scale;
          if (!Number.isFinite(val)) continue;
          const ref: CompsAuditRef = { sheet: `PDF p.${cell.page}`, address: `R${cell.rowIndex + 1}C${cell.colIndex + 1}`, label: `${entityName} — ${info.headerText}` };
          if (info.role === "FF_LOW") ffRow.low = { value: val, ref };
          else if (info.role === "FF_MID") ffRow.mid = { value: val, ref };
          else if (info.role === "FF_HIGH") ffRow.high = { value: val, ref };
        }
        if (ffRow.low !== undefined && ffRow.high !== undefined) tbl.footballField.push(ffRow);
        continue;
      }

      const rowMap = new Map<string, ParsedCellVal>();
      for (const cell of row.cells) {
        const info = colInfoByIdx.get(cell.colIndex);
        if (!info || isErrorToken(cell.rawText)) continue;
        const ref: CompsAuditRef = { sheet: `PDF p.${cell.page}`, address: `R${cell.rowIndex + 1}C${cell.colIndex + 1}`, label: `${entityName} — ${info.headerText}` };
        let val = MONEY_ROLES.has(info.role) ? Number(cell.parsed.valueMicro) / 1e6 : Number(cell.parsed.displayedValueMicro) / 1e6;
        if (MONEY_ROLES.has(info.role) && cell.appliedScale === 1n && info.scale > 1 && cell.scaleSource === "none") val *= info.scale;
        if (Number.isFinite(val)) {
          rowMap.set(info.key, {
            value: val,
            rawNumeric: val,
            explicitPct: cell.parsed.isPercent,
            headerHasPct: info.headerHasPct,
            ref,
          });
        }
      }
      if (rowMap.size === 0) continue;
      if (summaryKind) tbl.summaries.push({ sheetName: tbl.sheetName, stat: summaryKind, values: rowMap });
      else tbl.peers.push({ sheetName: tbl.sheetName, name: entityName, isPrecedent: isPrec, values: rowMap });
    }

    if (tbl.peers.length > 0 || tbl.footballField.length > 0 || tbl.formulaErrors.length > 0) {
      tables.push(tbl);
      if (!globalCcy) globalCcy = tblCcy;
      if (globalScale === 1 && tblScale > 1) globalScale = tblScale;
    }
  }

  if (tables.length === 0) return null;
  return { currency: (globalCcy || "USD").toUpperCase(), moneyScale: globalScale, tables, warnings };
}

function scoreToCompsGrade(score: number): CompsAuditMetrics["compsGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runCompsFootballFieldAudit(
  input: CompsAuditInput,
  options: CompsAuditOptions = {},
): CompsFootballFieldReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "comps_model.xlsx";
  const evaluatedAtIso = new Date().toISOString();

  const parsed =
    (input.xlsxModel ? parseCompsWorkbook(input.xlsxModel, options.currency) : null) ??
    (input.pdfDoc ? parseCompsPdf(input.pdfDoc, options.currency) : null);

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
        peerCount: 0,
        precedentCount: 0,
        footballFieldCount: 0,
        compsScore: 0,
        compsGrade: "N/A",
      },
      peers: [],
      footballField: [],
      checks: [],
      warnings: ["No Public Trading Comps, Precedent M&A Transactions, or Football-Field Valuation Matrix detected."],
    };
  }

  const ccy = parsed.currency;
  const warnings: string[] = [...parsed.warnings];
  const checks: CompsAuditCheck[] = [];
  const peerSnapshots: CompsPeerSnapshot[] = [];
  const footballFieldBars: CompsFootballFieldBar[] = [];
  let seq = 1;

  const pushCheck = (c: Omit<CompsAuditCheck, "id">) => {
    checks.push({ id: `CMP-${seq++}`, ...c });
  };

  // RT118-06: Keep Public Trading Comps strictly separate from Precedent M&A Transaction multiples!
  const tradingEvRev: number[] = [];
  const tradingEvEbitda: number[] = [];
  const tradingEvEbit: number[] = [];
  const tradingPe: number[] = [];
  const precEvEbitda: number[] = [];
  const precEvRev: number[] = [];
  const allPremiums: number[] = [];

  for (const tbl of parsed.tables) {
    const tblCcy = tbl.currency || ccy;
    // RT118-15: Scale-proportional default tolerance (0.05% of scale, min $100 — never clamping $B tables to $100K!)
    const defaultMoneyTol = Math.max(100, tbl.moneyScale * 0.0005);
    const moneyTol = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0 ? options.materiality : defaultMoneyTol;
    const pctTol = 0.35;
    const multTolFor = (exp: number) => Math.max(0.05, Math.min(0.15, 0.01 * Math.abs(exp)));

    for (const sw of tbl.staleCacheWarnings) warnings.push(sw);

    for (const fe of tbl.formulaErrors) {
      pushCheck({
        kind: "COMPS_EVAL_ERROR",
        status: "FAIL",
        severity: "CRITICAL",
        sheetName: tbl.sheetName,
        entityName: fe.entity,
        title: `Formula Error in ${fe.entity} (${fe.colLabel})`,
        detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluates to ${fe.raw}.`,
        unit: "MONEY",
        currency: tblCcy,
        refs: [fe.ref],
      });
    }

    // Track valid positive peer multiples keyed by `${role}@${horizon}` (RT118-02 + RT118-05!)
    const tblMultiples = new Map<string, Array<{ entity: string; value: number; ref: CompsAuditRef; colInfo: ColInfo }>>();
    const addTblMult = (colInfo: ColInfo, entity: string, value: number, ref: CompsAuditRef) => {
      if (!tblMultiples.has(colInfo.key)) tblMultiples.set(colInfo.key, []);
      tblMultiples.get(colInfo.key)!.push({ entity, value, ref, colInfo });
    };

    const getByRole = (m: Map<string, ParsedCellVal>, role: CompsColRole, preferredHorizon?: string): ParsedCellVal | undefined => {
      if (preferredHorizon) {
        const exact = m.get(`${role}@${preferredHorizon}`);
        if (exact) return exact;
      }
      const def = m.get(`${role}@DEFAULT`);
      if (def) return def;
      for (const [k, v] of m.entries()) {
        if (k.startsWith(`${role}@`)) return v;
      }
      return undefined;
    };

    // Detect if unformatted Control Premium column is uniformly decimal fraction in (-1, 1)
    const premCols = tbl.colInfos.filter((ci) => ci.role === "CONTROL_PREMIUM");
    const premUnitIntervalByKey = new Map<string, boolean>();
    for (const pc of premCols) {
      const raws = tbl.peers
        .map((p) => p.values.get(pc.key))
        .filter((v): v is ParsedCellVal => Boolean(v && !v.explicitPct));
      premUnitIntervalByKey.set(pc.key, raws.length > 0 && raws.every((v) => Math.abs(v.rawNumeric ?? v.value) < 1));
    }

    for (const p of tbl.peers) {
      const m = p.values;
      const mcEntry = getByRole(m, "MARKET_CAP");
      const debtEntry = getByRole(m, "TOTAL_DEBT");
      const netDebtEntry = getByRole(m, "NET_DEBT");
      const leaseEntry = getByRole(m, "LEASE_LIABILITIES");
      const cashEntry = getByRole(m, "CASH");
      const prefEntry = getByRole(m, "PREFERRED_STOCK");
      const nciEntry = getByRole(m, "MINORITY_INTEREST");
      const evEntry = getByRole(m, "ENTERPRISE_VALUE");

      const firstEvRev = getByRole(m, "EV_REV");
      const firstEvEbitda = getByRole(m, "EV_EBITDA");
      const firstEvEbit = getByRole(m, "EV_EBIT");
      const firstPe = getByRole(m, "PE_RATIO");
      const firstPrem = getByRole(m, "CONTROL_PREMIUM");

      const offerEntry = getByRole(m, "OFFER_PRICE");
      const unaffEntry = getByRole(m, "UNAFFECTED_PRICE");
      const expectedPremForSnap =
        offerEntry && unaffEntry && unaffEntry.value > 0
          ? ((offerEntry.value - unaffEntry.value) / unaffEntry.value) * 100
          : undefined;
      const normSnapPrem = firstPrem
        ? normalizeControlPremiumPct(firstPrem, expectedPremForSnap, premUnitIntervalByKey.get(premCols[0]?.key ?? "") ?? false)
        : undefined;

      const snap: CompsPeerSnapshot = {
        sheetName: p.sheetName,
        currency: tblCcy,
        name: p.name,
        ticker: p.ticker,
        isPrecedent: p.isPrecedent,
        sharePrice: getByRole(m, "SHARE_PRICE")?.value,
        unaffectedPrice: unaffEntry?.value,
        offerPrice: offerEntry?.value,
        controlPremiumPct: normSnapPrem,
        marketCap: mcEntry?.value,
        totalDebt: debtEntry?.value,
        netDebt: netDebtEntry?.value,
        leaseLiabilities: leaseEntry?.value,
        preferredStock: prefEntry?.value,
        minorityInterest: nciEntry?.value,
        cash: cashEntry?.value,
        enterpriseValue: evEntry?.value,
        revenue: getByRole(m, "REVENUE")?.value,
        ebitda: getByRole(m, "EBITDA")?.value,
        ebit: getByRole(m, "EBIT")?.value,
        netIncome: getByRole(m, "NET_INCOME")?.value,
        eps: getByRole(m, "EPS")?.value,
        evToRev: firstEvRev?.value,
        evToEbitda: firstEvEbitda?.value,
        evToEbit: firstEvEbit?.value,
        peRatio: firstPe?.value,
      };
      peerSnapshots.push(snap);

      // 1. Enterprise Value Bridge Proof (RT118-15: supports both Debt/Cash AND Net Debt + Lease Liabilities + Preferred + NCI!)
      if (evEntry && mcEntry && (debtEntry || cashEntry || netDebtEntry || leaseEntry || prefEntry || nciEntry)) {
        const debtMinusCash =
          debtEntry || cashEntry
            ? (debtEntry?.value ?? 0) - (cashEntry?.value ?? 0)
            : (netDebtEntry?.value ?? 0);
        const expectedEv =
          mcEntry.value +
          debtMinusCash +
          (leaseEntry?.value ?? 0) +
          (prefEntry?.value ?? 0) +
          (nciEntry?.value ?? 0);
        const diff = evEntry.value - expectedEv;
        const ok = Math.abs(diff) <= moneyTol;
        const refs = [mcEntry, debtEntry, netDebtEntry, leaseEntry, prefEntry, nciEntry, cashEntry, evEntry].filter(Boolean).map((x) => x!.ref);
        pushCheck({
          kind: "COMPS_EV_BRIDGE",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "CRITICAL",
          sheetName: tbl.sheetName,
          entityName: p.name,
          title: `${p.name} — Enterprise Value Bridge Proof`,
          detail: `Mkt Cap (${formatCompsMoney(mcEntry.value, tblCcy)})${debtEntry || cashEntry ? ` + Debt (${formatCompsMoney(debtEntry?.value ?? 0, tblCcy)}) − Cash (${formatCompsMoney(cashEntry?.value ?? 0, tblCcy)})` : netDebtEntry ? ` + Net Debt (${formatCompsMoney(netDebtEntry.value, tblCcy)})` : ""}${leaseEntry ? ` + Leases (${formatCompsMoney(leaseEntry.value, tblCcy)})` : ""}${prefEntry ? ` + Pref (${formatCompsMoney(prefEntry.value, tblCcy)})` : ""}${nciEntry ? ` + NCI (${formatCompsMoney(nciEntry.value, tblCcy)})` : ""} = ${formatCompsMoney(expectedEv, tblCcy)} vs Reported EV ${formatCompsMoney(evEntry.value, tblCcy)}.`,
          expectedValue: expectedEv,
          actualValue: evEntry.value,
          variance: diff,
          unit: "MONEY",
          currency: tblCcy,
          refs,
        });
      }

      // 2. Per-Peer Valuation Multiples across ALL horizons (RT118-02 + RT118-05!)
      for (const ci of tbl.colInfos) {
        if (!MULTIPLE_ROLES.has(ci.role)) continue;
        const rep = m.get(ci.key);
        if (!rep) continue;

        const findMatchedDenom = (denRole: CompsColRole): ParsedCellVal | undefined => {
          // Strict same-horizon match first; only fall back to DEFAULT (or single un-tagged denominator if table has only 1 column of that role AND horizons aren't conflicting!)
          const exact = m.get(`${denRole}@${ci.horizon}`);
          if (exact) return exact;
          if (ci.horizon === "DEFAULT") {
            const colsOfRole = tbl.colInfos.filter((c) => c.role === denRole);
            if (colsOfRole.length === 1) return m.get(colsOfRole[0]!.key);
          } else {
            const def = m.get(`${denRole}@DEFAULT`);
            if (def) return def;
          }
          return undefined;
        };

        let numEntry: ParsedCellVal | undefined;
        let denEntry: ParsedCellVal | undefined;
        let altPePair: { num: ParsedCellVal; den: ParsedCellVal } | undefined;

        if (ci.role === "EV_REV") {
          numEntry = evEntry;
          denEntry = findMatchedDenom("REVENUE");
        } else if (ci.role === "EV_EBITDA") {
          numEntry = evEntry;
          denEntry = findMatchedDenom("EBITDA");
        } else if (ci.role === "EV_EBIT") {
          numEntry = evEntry;
          denEntry = findMatchedDenom("EBIT");
        } else if (ci.role === "PE_RATIO") {
          const ni = findMatchedDenom("NET_INCOME");
          const eps = findMatchedDenom("EPS");
          const sp = getByRole(m, "SHARE_PRICE");
          if (mcEntry && ni) {
            numEntry = mcEntry;
            denEntry = ni;
            if (sp && eps) altPePair = { num: sp, den: eps };
          } else if (sp && eps) {
            numEntry = sp;
            denEntry = eps;
          }
        }

        const label = ci.headerText;
        // RT118-05: Flag negative/zero denominator OR negative numerator multiples reported numerically instead of "NM", and NEVER include them in peer summary stats!
        const isDistressedInvalid =
          rep.value < 0 ||
          (denEntry !== undefined && denEntry.value <= 0) ||
          (numEntry !== undefined && numEntry.value < 0);

        if (isDistressedInvalid) {
          pushCheck({
            kind: "COMPS_OUTLIER_WATCH",
            status: "WARNING",
            severity: "MEDIUM",
            sheetName: tbl.sheetName,
            entityName: p.name,
            title: `${p.name} — Non-Meaningful ${label} Multiple (${rep.value.toFixed(1)}×)`,
            detail:
              denEntry !== undefined && denEntry.value <= 0
                ? `${label} reported as ${rep.value.toFixed(2)}× despite non-positive denominator (${formatCompsMoney(denEntry.value, tblCcy)}); must be marked "NM" and excluded from peer averages.`
                : numEntry !== undefined && numEntry.value < 0
                  ? `${label} reported as ${rep.value.toFixed(2)}× despite negative numerator (${formatCompsMoney(numEntry.value, tblCcy)}); mark "NM".`
                  : `${label} is negative (${rep.value.toFixed(2)}×); institutional comps should mark negative multiples "NM" so they do not distort peer averages.`,
            expectedValue: 0,
            actualValue: rep.value,
            variance: rep.value,
            unit: "MULTIPLE",
            currency: tblCcy,
            refs: [rep.ref, ...(denEntry ? [denEntry.ref] : []), ...(numEntry ? [numEntry.ref] : [])],
          });
          continue;
        }

        // Valid positive multiple -> include in table & separate trading/precedent stats!
        addTblMult(ci, p.name, rep.value, rep.ref);
        if (p.isPrecedent) {
          if (ci.role === "EV_EBITDA") precEvEbitda.push(rep.value);
          else if (ci.role === "EV_REV") precEvRev.push(rep.value);
        } else {
          if (ci.role === "EV_REV") tradingEvRev.push(rep.value);
          else if (ci.role === "EV_EBITDA") tradingEvEbitda.push(rep.value);
          else if (ci.role === "EV_EBIT") tradingEvEbit.push(rep.value);
          else if (ci.role === "PE_RATIO") tradingPe.push(rep.value);
        }

        if (numEntry && denEntry && denEntry.value > 0) {
          const expected = numEntry.value / denEntry.value;
          const diff = rep.value - expected;
          const ok = Math.abs(diff) <= multTolFor(expected);
          pushCheck({
            kind: "COMPS_MULTIPLE_PROOF",
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "HIGH",
            sheetName: tbl.sheetName,
            entityName: p.name,
            title: `${p.name} — ${label} Multiple Proof`,
            detail: `Implied ${label} = ${expected.toFixed(2)}× vs Reported ${rep.value.toFixed(2)}× (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)}×).`,
            expectedValue: expected,
            actualValue: rep.value,
            variance: diff,
            unit: "MULTIPLE",
            currency: tblCcy,
            refs: [numEntry.ref, denEntry.ref, rep.ref],
          });
        }
        // RT118-15: Also cross-verify Share Price ÷ EPS when both Market Cap/NI and Price/EPS are present!
        if (altPePair && altPePair.den.value > 0) {
          const expectedPs = altPePair.num.value / altPePair.den.value;
          const diffPs = rep.value - expectedPs;
          if (Math.abs(diffPs) > multTolFor(expectedPs)) {
            pushCheck({
              kind: "COMPS_MULTIPLE_PROOF",
              status: "WARNING",
              severity: "MEDIUM",
              sheetName: tbl.sheetName,
              entityName: p.name,
              title: `${p.name} — ${label} (Price ÷ EPS) Cross-Check`,
              detail: `Share Price (${formatCompsPrice(altPePair.num.value, tblCcy)}) ÷ EPS (${formatCompsPrice(altPePair.den.value, tblCcy)}) = ${expectedPs.toFixed(2)}× vs Reported ${label} ${rep.value.toFixed(2)}×.`,
              expectedValue: expectedPs,
              actualValue: rep.value,
              variance: diffPs,
              unit: "MULTIPLE",
              currency: tblCcy,
              refs: [altPePair.num.ref, altPePair.den.ref, rep.ref],
            });
          }
        }
      }

      // 3. Precedent M&A Takeover / Control Premium Proofs across all Control Premium columns (RT118-04!)
      for (const pc of premCols) {
        const premEntry = m.get(pc.key);
        if (!premEntry) continue;
        const expectedPrem =
          offerEntry && unaffEntry && unaffEntry.value > 0
            ? ((offerEntry.value - unaffEntry.value) / unaffEntry.value) * 100
            : undefined;
        const normPrem = normalizeControlPremiumPct(premEntry, expectedPrem, premUnitIntervalByKey.get(pc.key) ?? false);
        addTblMult(pc, p.name, normPrem, premEntry.ref);
        allPremiums.push(normPrem);
        if (expectedPrem !== undefined && offerEntry && unaffEntry) {
          const diff = normPrem - expectedPrem;
          const ok = Math.abs(diff) <= pctTol;
          pushCheck({
            kind: "COMPS_PRECEDENT_PREMIUM",
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "HIGH",
            sheetName: tbl.sheetName,
            entityName: p.name,
            title: `${p.name} — ${pc.headerText} Proof`,
            detail: `(${formatCompsPrice(offerEntry.value, tblCcy)} − ${formatCompsPrice(unaffEntry.value, tblCcy)}) ÷ ${formatCompsPrice(unaffEntry.value, tblCcy)} = ${expectedPrem.toFixed(1)}% vs Reported ${normPrem.toFixed(1)}%.`,
            expectedValue: expectedPrem,
            actualValue: normPrem,
            variance: diff,
            unit: "PCT",
            currency: tblCcy,
            refs: [offerEntry.ref, unaffEntry.ref, premEntry.ref],
          });
        }
      }
    }

    // 4. Statistical Outlier Watch (> 2.5× Peer Median on positive multiples with >= 3 peers)
    for (const entries of tblMultiples.values()) {
      if (entries.length < 3) continue;
      const info = entries[0]!.colInfo;
      if (!MULTIPLE_ROLES.has(info.role)) continue;
      const sorted = entries.map((e) => e.value).sort((a, b) => a - b);
      const med = excelPercentileInc(sorted, 0.5);
      if (med > 0) {
        for (const e of entries) {
          if (e.value > med * 2.5) {
            pushCheck({
              kind: "COMPS_OUTLIER_WATCH",
              status: "WARNING",
              severity: "MEDIUM",
              sheetName: tbl.sheetName,
              entityName: e.entity,
              title: `${e.entity} — Valuation Outlier (${info.headerText} = ${e.value.toFixed(1)}× vs ${med.toFixed(1)}× Median)`,
              detail: `${e.entity} trades at ${(e.value / med).toFixed(1)}× the peer median (${med.toFixed(1)}×), skewing the unadjusted peer Mean.`,
              expectedValue: med,
              actualValue: e.value,
              variance: e.value - med,
              unit: "MULTIPLE",
              currency: tblCcy,
              refs: [e.ref],
            });
          }
        }
      }
    }

    // 5. Summary Stats Reconciliation (Mean, Median, Q1, Q3) per exact `(role, horizon)` column!
    const statLabel: Record<SummaryStatKind, string> = {
      MEAN: "Mean",
      MEDIAN: "Median",
      P25: "25th Percentile (Q1)",
      P75: "75th Percentile (Q3)",
    };
    for (const sumRow of tbl.summaries) {
      for (const ci of tbl.colInfos) {
        if (!MULTIPLE_ROLES.has(ci.role) && ci.role !== "CONTROL_PREMIUM") continue;
        const reported = sumRow.values.get(ci.key);
        if (!reported) continue;
        const peerEntries = tblMultiples.get(ci.key) ?? [];
        const vals = peerEntries.map((e) => e.value);
        if (vals.length === 0) continue;
        const sorted = [...vals].sort((a, b) => a - b);
        const expected =
          sumRow.stat === "MEAN"
            ? vals.reduce((a, b) => a + b, 0) / vals.length
            : sumRow.stat === "MEDIAN"
              ? excelPercentileInc(sorted, 0.5)
              : sumRow.stat === "P25"
                ? excelPercentileInc(sorted, 0.25)
                : excelPercentileInc(sorted, 0.75);
        const isPct = ci.role === "CONTROL_PREMIUM";
        const actualVal = isPct ? normalizeControlPremiumPct(reported, expected, premUnitIntervalByKey.get(ci.key) ?? false) : reported.value;
        const tol = isPct ? pctTol : multTolFor(expected);
        const diff = actualVal - expected;
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "COMPS_SUMMARY_STATS",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "CRITICAL",
          sheetName: tbl.sheetName,
          entityName: statLabel[sumRow.stat],
          title: `${statLabel[sumRow.stat]} ${ci.headerText} Reconciliation (N=${vals.length})`,
          detail: `Recomputed ${statLabel[sumRow.stat]} across ${vals.length} peers = ${isPct ? `${expected.toFixed(1)}%` : `${expected.toFixed(2)}×`} vs Reported ${isPct ? `${actualVal.toFixed(1)}%` : `${actualVal.toFixed(2)}×`} (var ${diff >= 0 ? "+" : ""}${isPct ? `${diff.toFixed(2)} pp` : `${diff.toFixed(2)}×`}).`,
          expectedValue: expected,
          actualValue: actualVal,
          variance: diff,
          unit: isPct ? "PCT" : "MULTIPLE",
          currency: tblCcy,
          refs: [reported.ref, ...peerEntries.map((e) => e.ref)],
        });
      }
    }

    // 6. Football-Field Valuation Matrix Proofs (RT118-03: STRICT `low <= high + 1e-9` ordering — NEVER allowing inverted bars!)
    for (const ff of tbl.footballField) {
      if (!ff.low || !ff.high) continue;
      footballFieldBars.push({
        sheetName: ff.sheetName,
        currency: tblCcy,
        methodology: ff.methodology,
        low: ff.low.value,
        midpoint: ff.mid?.value,
        high: ff.high.value,
        unit: ff.unit,
      });
      const ffMidTol = ff.unit === "MONEY" ? moneyTol : ff.unit === "PRICE" ? 0.05 : 0.05;
      const orderedOk = ff.low.value <= ff.high.value + 1e-9;
      const fmtFf = (v: number) =>
        ff.unit === "MONEY" ? formatCompsMoney(v, tblCcy) : ff.unit === "PRICE" ? formatCompsPrice(v, tblCcy) : `${v.toFixed(2)}×`;
      pushCheck({
        kind: "COMPS_FOOTBALL_FIELD_RANGE",
        status: orderedOk ? "PASS" : "FAIL",
        severity: orderedOk ? "INFO" : "CRITICAL",
        sheetName: tbl.sheetName,
        entityName: ff.methodology,
        title: `Football Field — ${ff.methodology} Range Ordering (Low <= High)`,
        detail: orderedOk
          ? `Low (${fmtFf(ff.low.value)}) <= High (${fmtFf(ff.high.value)}).`
          : `Inverted Football-Field bar: Low (${fmtFf(ff.low.value)}) exceeds High (${fmtFf(ff.high.value)})!`,
        expectedValue: ff.high.value,
        actualValue: ff.low.value,
        variance: ff.high.value - ff.low.value,
        unit: ff.unit,
        currency: tblCcy,
        refs: [ff.low.ref, ff.high.ref],
      });

      if (ff.mid) {
        const expectedMid = (ff.low.value + ff.high.value) / 2;
        const diff = ff.mid.value - expectedMid;
        const ok = Math.abs(diff) <= ffMidTol;
        pushCheck({
          kind: "COMPS_FOOTBALL_FIELD_RANGE",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "HIGH",
          sheetName: tbl.sheetName,
          entityName: ff.methodology,
          title: `Football Field — ${ff.methodology} Midpoint Proof`,
          detail: `(Low + High) ÷ 2 = ${fmtFf(expectedMid)} vs Reported Midpoint ${fmtFf(ff.mid.value)}.`,
          expectedValue: expectedMid,
          actualValue: ff.mid.value,
          variance: diff,
          unit: ff.unit,
          currency: tblCcy,
          refs: [ff.low.ref, ff.mid.ref, ff.high.ref],
        });
      }
    }
  }

  const statPair = (arr: number[]) => {
    if (arr.length === 0) return { mean: undefined, median: undefined };
    const sorted = [...arr].sort((a, b) => a - b);
    return {
      mean: arr.reduce((a, b) => a + b, 0) / arr.length,
      median: excelPercentileInc(sorted, 0.5),
    };
  };
  const evRevStats = statPair(tradingEvRev);
  const evEbitdaStats = statPair(tradingEvEbitda);
  const evEbitStats = statPair(tradingEvEbit);
  const peStats = statPair(tradingPe);
  const precEbitdaStats = statPair(precEvEbitda);
  const precRevStats = statPair(precEvRev);
  const premStats = statPair(allPremiums);

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CompsFootballFieldReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let penalty = 0;
  for (const c of checks) {
    if (c.status === "FAIL") penalty += c.severity === "CRITICAL" ? 20 : 12;
    else if (c.status === "WARNING") penalty += 6;
  }
  const compsScore = checks.length === 0 ? 0 : Math.max(0, Math.round(100 - penalty));

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency: ccy,
      peerCount: peerSnapshots.filter((p) => !p.isPrecedent).length,
      precedentCount: peerSnapshots.filter((p) => p.isPrecedent).length,
      footballFieldCount: footballFieldBars.length,
      medianEvToRev: evRevStats.median,
      meanEvToRev: evRevStats.mean,
      medianEvToEbitda: evEbitdaStats.median,
      meanEvToEbitda: evEbitdaStats.mean,
      medianEvToEbit: evEbitStats.median,
      meanEvToEbit: evEbitStats.mean,
      medianPe: peStats.median,
      meanPe: peStats.mean,
      precedentMedianEvToEbitda: precEbitdaStats.median,
      precedentMedianEvToRev: precRevStats.median,
      medianControlPremiumPct: premStats.median,
      compsScore,
      compsGrade: checks.length === 0 ? "N/A" : scoreToCompsGrade(compsScore),
    },
    peers: peerSnapshots,
    footballField: footballFieldBars,
    checks,
    warnings,
  };
}

export function renderCompsFootballFieldMarkdown(
  report: CompsFootballFieldReport,
  engagement?: EngagementMetadata,
): string {
  // RT118-19: Strip CSI/OSC/DCS/APC/PM/SOS ANSI escapes, control/bidi/line-sep/lone-surrogates, AND escape `[*_~#\[\]|`<>]`!
  const escMd = (v: unknown): string =>
    String(v ?? "")
      .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b[\]PX^_][^\x07\x1b]*(?:\x07|\x1b\\)|\x1b[@-Z\\-_]/g, "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF\uFFFE\uFFFF]/g, "")
      .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/([|[\]`*_~#])/g, "\\$1")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .trim();

  const m = report.metrics;
  const safeCcy = escMd(m.currency || "USD");
  const fmtFin = (v: number | undefined, d: number, suffix: string) =>
    v !== undefined && Number.isFinite(v) ? `${v.toFixed(d)}${suffix}` : "—";
  const fmt = (v: number | undefined, u: CompsAuditCheck["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "PRICE") return `${sgn}${formatCompsPrice(v, c)}`;
    return `${sgn}${formatCompsMoney(v, c)}`;
  };

  const lines: string[] = [
    "# Crossfoot Institutional Public Comps, Precedent M&A & Football-Field Valuation Audit Memo",
    "",
    `- **Client / Deal:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period / Scope:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **Comps & Valuation Audit Score:** **${m.compsScore}/100 (Grade ${m.compsGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    `- **Coverage:** ${m.peerCount} Trading Peers · ${m.precedentCount} Precedent Deals · ${m.footballFieldCount} Football-Field Bars`,
    `- **Trading Peer Medians:** EV/EBITDA ${fmtFin(m.medianEvToEbitda, 2, "×")} · EV/Rev ${fmtFin(m.medianEvToRev, 2, "×")} · P/E ${fmtFin(m.medianPe, 1, "×")}${m.precedentMedianEvToEbitda !== undefined ? ` · Precedent Med EV/EBITDA ${fmtFin(m.precedentMedianEvToEbitda, 2, "×")}` : ""} · Control Premium ${fmtFin(m.medianControlPremiumPct, 1, "%")}`,
    "",
    "## Comps, Precedent Transactions & Football-Field Checks",
    "| ID | Entity / Method | Check | Expected | Actual | Variance | Status | Detail |",
    "| --- | --- | --- | ---: | ---: | ---: | :---: | --- |",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.entityName)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency || safeCcy, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency || safeCcy, false))} | ${escMd(fmt(c.variance, c.unit, c.currency || safeCcy, true))} | **${c.status}** | ${escMd(c.detail)} |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Warnings");
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n");
}
