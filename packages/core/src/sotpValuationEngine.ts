/**
 * Crossfoot v13.0.0 — LANDMARK 1,430 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #8: Institutional Sum-of-the-Parts (SOTP) Conglomerate Valuation,
 * Corporate Overhead Drag, HoldCo Discount / NAV & Spin-Off Bridge Audit Engine
 *
 * Hardened across ALL 33 Round 120 Independent Staff Red-Team findings (`RT120-01` .. `RT120-33`).
 */

import { KNOWN_FX_CURRENCIES } from "./fx.ts";
import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type SotpCheckKind =
  | "SOTP_SEGMENT_VALUATION"
  | "SOTP_GROSS_EV_FOOTING"
  | "SOTP_EQUITY_BRIDGE"
  | "SOTP_PER_SHARE_AND_DISCOUNT"
  | "SOTP_CONCENTRATION_WATCH"
  | "SOTP_EVAL_ERROR";

export interface SotpAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface SotpAuditCheck {
  id: string;
  kind: SotpCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sheetName: string;
  segmentName: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "PRICE" | "SHARES";
  currency: string;
  refs: SotpAuditRef[];
}

export interface SotpSegmentSnapshot {
  sheetName: string;
  currency: string;
  name: string;
  kind: "OPERATING" | "CORPORATE_DRAG" | "NON_OPERATING";
  methodology?: string;
  metricValue?: number;
  appliedMultipleX?: number;
  ownershipStakePct: number; // default 100
  reportedEv?: number;
  impliedEv?: number;
  evShareOfGrossPct?: number;
}

export interface SotpAuditMetrics {
  currency: string;
  operatingSegmentCount: number;
  hasCorporateDrag: boolean;
  operatingSegmentsEv?: number;
  corporateDragEv?: number;
  nonOperatingAssetsEv?: number;
  consolidatedSotpEv?: number;
  netDebtAndClaims?: number;
  impliedEquityValue?: number;
  fullyDilutedShares?: number;
  impliedNavPerShare?: number;
  currentSharePrice?: number;
  currentMarketCap?: number;
  impliedUpsidePct?: number;
  conglomerateDiscountPct?: number;
  corporateDragPctOfOpEv?: number;
  largestSegmentSharePct?: number;
  sotpScore: number; // 0..100
  sotpGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface SotpValuationReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: SotpAuditMetrics;
  segments: SotpSegmentSnapshot[];
  checks: SotpAuditCheck[];
  warnings: string[];
}

export interface SotpAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface SotpAuditOptions {
  currency?: string;
  materiality?: number;
  currentSharePrice?: number;
  fullyDilutedShares?: number;
}

type SotpColRole =
  | "METHODOLOGY"
  | "METRIC"
  | "MULTIPLE"
  | "STAKE_PCT"
  | "IMPLIED_EV"
  | "EV_SHARE_PCT";

type SotpBridgeKey =
  | "TOTAL_SOTP_EV"
  | "NET_DEBT"
  | "NET_CASH"
  | "TOTAL_DEBT"
  | "CASH"
  | "PREFERRED_STOCK"
  | "MINORITY_INTEREST"
  | "PENSION_LEASES"
  | "TAX_LEAKAGE_FRICTION"
  | "IMPLIED_EQUITY_VALUE"
  | "FD_SHARES"
  | "IMPLIED_NAV_PER_SHARE"
  | "CURRENT_SHARE_PRICE"
  | "CURRENT_MARKET_CAP"
  | "IMPLIED_UPSIDE_PCT"
  | "CONGLOMERATE_DISCOUNT_PCT";

const SOTP_MONEY_ROLES = new Set<SotpColRole>(["METRIC", "IMPLIED_EV"]);
const ADDITIVE_BRIDGE_KEYS = new Set<SotpBridgeKey>([
  "TOTAL_DEBT",
  "CASH",
  "PREFERRED_STOCK",
  "MINORITY_INTEREST",
  "PENSION_LEASES",
  "TAX_LEAKAGE_FRICTION",
]);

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

export function formatSotpMoney(val: number, ccy = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = ccySym(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

export function formatSotpPrice(val: number, ccy = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = ccySym(ccy);
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  return `${sign}${sym}${abs > 0 && abs < 1 ? abs.toFixed(4) : abs.toFixed(2)}`;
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
      if (!cl || /\bshares?\s+in\b/i.test(cl)) continue;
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

/** RT120-09: Detect share-count scale declared in the sheet/PDF banner (e.g. "($ in millions, shares in millions)")! */
function detectBannerShareScale(banner: string): number {
  const m = banner.match(/\bshares?\s+(?:are\s+)?in\s+(billions?|bn|millions?|mm|mn|thousands?|000s?)\b/i);
  if (!m) return 1;
  const u = m[1]!.toLowerCase();
  if (u.startsWith("b")) return 1e9;
  if (u.startsWith("m")) return 1e6;
  if (u.startsWith("t") || u.startsWith("0")) return 1e3;
  return 1;
}

function detectShareRowScale(labelText: string, bannerShareScale = 1): number {
  const s = detectScale(labelText);
  if (s) return s;
  const parenClauses = [...labelText.matchAll(/\(([^)]+)\)/g)].map((m) => (m[1] ?? "").trim());
  for (const cl of parenClauses) {
    if (/^(?:in\s+)?(?:b|bn|billions?)$/i.test(cl)) return 1e9;
    if (/^(?:in\s+)?(?:m|mm|mn|millions?)$/i.test(cl)) return 1e6;
    if (/^(?:in\s+)?(?:k|000s?|thousands?)$/i.test(cl)) return 1e3;
  }
  return bannerShareScale;
}

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

function classifySotpColHeader(rawHdr: string): SotpColRole | null {
  const low = rawHdr.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 90) return null;

  if (/\b(?:valuation\s+method(?:ology)?|method(?:ology)?|basis|valuation\s+basis)\b/i.test(low)) return "METHODOLOGY";
  // RT120-04: Never place `\b` next to `%` (`%` is `\W`!) so "% of EV", "% of Total EV", "EV %", "EV%", "SOTP %" all match!
  if (/(?:^|[\s(])(?:%\s+of\s+(?:total\s+)?(?:ev|sotp|value)|(?:ev|sotp)\s*(?:%|mix|weight))(?=$|[\s)])/i.test(low)) {
    return "EV_SHARE_PCT";
  }
  if (/\b(?:ownership|stake|economic\s+interest|equity\s+stake)\b|%\s+owned/i.test(low)) return "STAKE_PCT";
  // RT120-07: Allow optional period/adj qualifiers inside EV / NTM EBITDA, EV / FY25E EBITDA, P / E before IMPLIED_EV!
  if (
    (/\b(?:applied\s+mult(?:iple)?|valuation\s+mult(?:iple)?|target\s+mult(?:iple)?|mult(?:iple)?(?:\s*\(?x\)?)?)\b/i.test(low) ||
      /\b(?:ev|p)\s*\/\s*(?:(?:ntm|ltm|ttm|fy\d{2,4}e?|cy\d{2,4}e?|20\d{2}e?|forward|adj\.?|segment)\s*)*(?:ebitda|ebit|rev(?:enue)?|sales|fcf|arr|noi|e|earnings|net\s+income)\b/i.test(low)) &&
    !/\bliq(?:uidation)?\b|\bpref(?:erence)?\b/i.test(low)
  ) {
    return "MULTIPLE";
  }
  // RT120-07: Exclude ANY `/` ratio from IMPLIED_EV!
  if (
    /\b(?:implied\s+(?:ev|enterprise\s+value|value)|segment\s+(?:ev|enterprise\s+value|value)|sotp\s+(?:ev|value)|attributed\s+ev|enterprise\s+value|\bev\b(?:\s*\([^)]*\))?)\b/i.test(low) &&
    !/\bper\s+share|\/|%/i.test(low)
  ) {
    return "IMPLIED_EV";
  }
  if (/\b(?:ntm|ltm|ttm|fy\d{2,4}e?|cy\d{2,4}e?|20\d{2}e?|forward|segment|adj\.?)?\s*(?:ebitda|ebit|revenue|sales|fcf|free\s+cash\s+flow|arr|noi|operating\s+income|net\s+income|metric)\b/i.test(low) && !/\bmargin|%|growth|\/|mult/i.test(low)) {
    return "METRIC";
  }
  return null;
}

/** RT120-05 + RT120-11 + RT120-13 + RT120-22 + RT120-26: Context-aware bridge row classifier! */
function classifyBridgeRowLabel(rawLabel: string, inBridgeSection: boolean): SotpBridgeKey | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 110) return null;

  if (/\b(?:conglomerate|holdco|holding\s+company|sotp)\s+discount\b|\bdiscount\s+to\s+(?:sotp|nav)\b/i.test(low)) return "CONGLOMERATE_DISCOUNT_PCT";
  // RT120-26: Exclude scenario labels ("Upside Case", "Upside Scenario")!
  if (
    !/\b(?:case|scenario|sensitivity|potential\s+ebitda)\b/i.test(low) &&
    (/\bimplied\s+upside\b|\bupside\s*\/\s*\(?downside\)?\b|\bupside\s*(?:%|to\s+(?:nav|sotp)|vs\.?)|\bpremium\s*\/\s*\(?discount\)?\s*%?/i.test(low))
  ) {
    return "IMPLIED_UPSIDE_PCT";
  }
  if (/\b(?:current|market|spot|unaffected)\s+(?:share\s+)?price\b/i.test(low)) return "CURRENT_SHARE_PRICE";
  if (/\b(?:current|spot|unaffected)?\s*market\s+cap(?:italization)?\b/i.test(low)) return "CURRENT_MARKET_CAP";
  // RT120-05: Match "Implied NAV / Share", "Equity Value / Share", "SOTP / Sh" BEFORE IMPLIED_EQUITY_VALUE!
  if (/\b(?:implied\s+)?(?:sotp|nav|equity)(?:\s+value)?\s*(?:per\s+share|\/\s*sh(?:are)?)\b|\bimplied\s+(?:share\s+price|value\s*(?:per\s+share|\/\s*sh(?:are)?))\b/i.test(low)) {
    return "IMPLIED_NAV_PER_SHARE";
  }
  if (/\b(?:fully\s+diluted\s+shares|fd\s+shares|diluted\s+shares(?:\s+outstanding)?|share\s+count)\b/i.test(low) && !/\bprice|per\s+share|\/\s*sh|%/i.test(low)) {
    return "FD_SHARES";
  }
  if (/\b(?:implied\s+)?(?:sotp\s+)?(?:equity\s+value|net\s+asset\s+value|\bnav\b)\b/i.test(low) && !/\bper\s+share|\/\s*sh(?:are)?|%/i.test(low)) {
    return "IMPLIED_EQUITY_VALUE";
  }
  if (
    !/\boperating\b/i.test(low) &&
    (/\b(?:consolidated|total|gross)\s+(?:sotp\s+)?(?:enterprise\s+value|ev)\b|\bsum[\s-]+of[\s-]+the[\s-]+parts\s+(?:ev|enterprise\s+value)\b/i.test(low))
  ) {
    return "TOTAL_SOTP_EV";
  }

  // RT120-13: Require inBridgeSection OR explicit bridge prefix/exact label for Debt/Cash/Claims so operating segments like "Debt Advisory" or "Cash Management Software" NEVER trigger the bridge!
  const hasBridgePrefix = /^(?:less|minus|plus|add|\(-\)|\(\+\))\s*:?\s*/i.test(low);
  if (/\bnet\s+cash\b/i.test(low) && (inBridgeSection || hasBridgePrefix || /^net\s+cash\b/i.test(low))) return "NET_CASH";
  if (/\bnet\s+debt\b/i.test(low) && (inBridgeSection || hasBridgePrefix || /^net\s+debt\b/i.test(low))) return "NET_DEBT";
  if (
    (inBridgeSection || hasBridgePrefix || /^(?:total|gross|short[\s-]*term|long[\s-]*term)\s+debt\b/i.test(low)) &&
    /\b(?:(?:total|gross|short[\s-]*term|long[\s-]*term|subordinated|convertible)\s+debt|debt|senior\s+notes?|term\s+loan(?:\s+[a-z0-9]+)?|revolver|credit\s+facility)\b/i.test(low) &&
    !/\bnet\s+debt\b/i.test(low)
  ) {
    return "TOTAL_DEBT";
  }
  if (
    (inBridgeSection || hasBridgePrefix || /^cash(?:\s+(?:&|and)\s+(?:equivalents|marketable\s+securities|st\s+investments))?$/i.test(low)) &&
    /\b(?:cash(?:\s+(?:&|and)\s+(?:equivalents|marketable\s+securities|st\s+investments))?|marketable\s+securities|short[\s-]*term\s+investments)\b/i.test(low) &&
    !/\bnet\s+cash\b/i.test(low)
  ) {
    return "CASH";
  }
  if (
    (inBridgeSection || hasBridgePrefix || /^preferred\s+(?:stock|equity)\b/i.test(low)) &&
    /\bpreferred\s+(?:stock|equity)\b/i.test(low)
  ) {
    return "PREFERRED_STOCK";
  }
  if (
    (inBridgeSection || hasBridgePrefix || /^(?:minority\s+interest|non[\s-]*controlling\s+interest|nci)\b/i.test(low)) &&
    /\b(?:minority\s+interest|non[\s-]*controlling\s+interest|\bnci\b)\b/i.test(low)
  ) {
    return "MINORITY_INTEREST";
  }
  if (
    (inBridgeSection || hasBridgePrefix || /^(?:underfunded\s+|unfunded\s+)?(?:pension|lease\s+liabilities)\b/i.test(low)) &&
    /\b(?:pension(?:\s+obligations?|\s+liabilities?)?|underfunded\s+pension|unfunded\s+pension|lease\s+liabilities)\b/i.test(low)
  ) {
    return "PENSION_LEASES";
  }
  // RT120-11: Support Tax Leakage / Spin-Off Friction / Restructuring Costs in bridge!
  if (
    (inBridgeSection || hasBridgePrefix) &&
    /\b(?:tax\s+leakage|spin[\s-]*off\s+(?:costs?|friction|expenses?)|break[\s-]*up\s+(?:costs?|friction)|transaction\s+(?:costs?|fees?)|restructuring\s+costs?)\b/i.test(low)
  ) {
    return "TAX_LEAKAGE_FRICTION";
  }

  return null;
}

/** RT120-24: Recognize "Corporate & Other", "Corporate", "Unallocated Costs", "Corporate SG&A", "Corporate Adjustments"! */
function classifySegmentKind(name: string): SotpSegmentSnapshot["kind"] {
  const low = name.trim().toLowerCase();
  if (
    /\b(?:corporate\s+(?:overhead|expense|cost|drag|hq|unallocated|(?:&|and)\s+other|sg&a|adjustments?|center|items?)|unallocated(?:\s+(?:corporate|overhead|expense|costs?|items?|other))?|holdco\s+(?:cost|expense|overhead)|headquarters|central\s+overhead|eliminations?)\b/i.test(low) ||
    /^corporate$/i.test(low)
  ) {
    return "CORPORATE_DRAG";
  }
  if (/\b(?:non[\s-]*operating|listed\s+(?:stake|equity|securities|investment)|public\s+stake|jv\s+stake|joint\s+venture|minority\s+stake|real\s+estate\s+holdings?|nol|tax\s+assets?|equity\s+investments?)\b/i.test(low)) {
    return "NON_OPERATING";
  }
  return "OPERATING";
}

/** RT120-14: Skip operating segment subtotals ("Total Operating EV", "Total Operating Business EV", "Operating Enterprise Value", "Gross Segment EV")! */
function isSubtotalSegmentName(name: string): boolean {
  const low = name.trim().toLowerCase();
  return /^(?:sub[\s-]*total|total\s+operating|operating\s+(?:segments?|businesses?|divisions?)?\s*(?:sub[\s-]*total|total|ev|enterprise\s+value)|gross\s+segment\s+(?:ev|enterprise\s+value))\b/i.test(low);
}

function isWaterfallOrCapTableRow(name: string): boolean {
  return /\b(?:series\s+[a-z]\s+preferred|common\s+stock|liquidation\s+preference)\b/i.test(name);
}

function parseSotpNumber(
  raw: string,
  kind: "MONEY" | "MULTIPLE" | "PCT" | "PRICE" | "SHARES",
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
  if (kind === "MONEY" || kind === "SHARES") {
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

interface RawSotpSegment {
  sheetName: string;
  name: string;
  kind: SotpSegmentSnapshot["kind"];
  methodology?: string;
  metric?: { value: number; ref: SotpAuditRef };
  multipleX?: { value: number; ref: SotpAuditRef };
  stakePct?: { value: number; rawNum: number; explicitPct: boolean; ref: SotpAuditRef };
  reportedEv?: { value: number; ref: SotpAuditRef };
  evSharePct?: { value: number; rawNum: number; explicitPct: boolean; ref: SotpAuditRef };
}

interface BridgeEntry {
  value: number;
  rawNum: number;
  explicitPct: boolean;
  label: string;
  ref: SotpAuditRef;
}

interface ParsedSotpData {
  sheetName: string;
  currency: string;
  moneyScale: number;
  segments: RawSotpSegment[];
  bridge: Partial<Record<SotpBridgeKey, BridgeEntry>>;
  bridgeAdditive: Partial<Record<SotpBridgeKey, BridgeEntry[]>>;
  formulaErrors: Array<{ segment: string; colLabel: string; raw: string; ref: SotpAuditRef }>;
  warnings: string[];
}

/** RT120-10: Handle 0% stakes cleanly and allow EV_SHARE_PCT > 1.05 when negative corporate drag pushes operating share above 100%! */
function normalizeSotpPctColumn(
  entries: Array<{ value: number; rawNum: number; explicitPct: boolean } | undefined>,
  isStakeCol: boolean,
): void {
  const unformatted = entries.filter((e): e is { value: number; rawNum: number; explicitPct: boolean } => e !== undefined && !e.explicitPct);
  if (unformatted.length === 0) return;
  if (isStakeCol) {
    const allFrac = unformatted.every((e) => e.rawNum >= 0 && e.rawNum <= 1.0001) && unformatted.some((e) => e.rawNum > 0);
    for (const e of unformatted) e.value = allFrac ? e.rawNum * 100 : e.rawNum;
    return;
  }
  const rawSum = entries.reduce((a, e) => (!e ? a : a + (e.explicitPct ? e.value / 100 : e.rawNum)), 0);
  const allSmallFrac = unformatted.every((e) => Math.abs(e.rawNum) <= 3.0);
  const asFrac = allSmallFrac && rawSum >= 0.7 && rawSum <= 1.35;
  for (const e of unformatted) e.value = asFrac ? e.rawNum * 100 : e.rawNum;
}

function parseSotpWorkbook(wb: XlsxWorkbookModel, overrideCcy?: string): ParsedSotpData | null {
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

  const candidates: Array<{ data: ParsedSotpData; score: number }> = [];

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
      // RT120-18: Preserve exact Excel error code (#DIV/0!, #REF!, etc.) when available!
      const errTok =
        typeof cell.evaluatedValue === "string" && isErrorToken(cell.evaluatedValue)
          ? cell.evaluatedValue.trim()
          : typeof cell.cachedValue === "string" && isErrorToken(cell.cachedValue)
            ? cell.cachedValue.trim()
            : cell.formula && /\/\s*0(?:\D|$)/.test(cell.formula)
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
    const hasSotpBanner = /\b(?:sotp|sum[\s-]+of[\s-]+the[\s-]+parts|conglomerate|break[\s-]*up|spin[\s-]*off|nav\s+bridge)\b/i.test(banner);
    // RT120-17: Reject obvious LBO / Buyout / Debt / Cap-Table workbooks unless explicitly marked SOTP!
    if (!hasSotpBanner && /\b(?:lbo|leveraged\s+buyout|sources\s*&\s*uses|sponsor\s+moic|debt\s+schedule|cap\s+table)\b/i.test(banner)) {
      continue;
    }

    const sheetScale = detectScale(banner) ?? 1;
    const bannerShareScale = detectBannerShareScale(banner);
    const sheetCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();

    // Find SOTP segment header row
    let hdrRow = -1;
    let roleByCol = new Map<number, { role: SotpColRole; headerText: string; scale: number }>();
    let metricCols: Array<{ col: number; headerText: string; scale: number }> = [];
    let evCols: Array<{ col: number; headerText: string; scale: number }> = [];
    let multCols: Array<{ col: number; headerText: string; scale: number }> = [];
    let nameCol: number | undefined;
    let firstRoleCol = Infinity;

    for (let r = 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const candRoles = new Map<number, { role: SotpColRole; headerText: string; scale: number }>();
      const candMetricCols: Array<{ col: number; headerText: string; scale: number }> = [];
      const candEvCols: Array<{ col: number; headerText: string; scale: number }> = [];
      const candMultCols: Array<{ col: number; headerText: string; scale: number }> = [];
      let candFirst = Infinity;
      let candName: number | undefined;
      let looksLikeNonSotp = false;

      for (let c = 1; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell || !cell.raw.trim() || cell.num !== undefined) continue;
        if (/\b(?:ticker|liquidation\s+pref|liq\s+mult|seniority|participating|control\s+premium|deal\s+value|entry\s+multiple|exit\s+multiple)\b/i.test(cell.raw)) {
          looksLikeNonSotp = true;
        }
        const role = classifySotpColHeader(cell.raw);
        if (role) {
          const entry = { col: c, headerText: cell.raw.trim(), scale: detectScale(cell.raw) ?? sheetScale };
          if (role === "METRIC") candMetricCols.push(entry);
          if (role === "IMPLIED_EV") candEvCols.push(entry);
          if (role === "MULTIPLE") candMultCols.push(entry);
          if (![...candRoles.values()].some((v) => v.role === role)) {
            candRoles.set(c, { role, headerText: entry.headerText, scale: entry.scale });
            if (c < candFirst) candFirst = c;
          }
        } else if (candName === undefined && /^\s*(?:segment|business(?:\s+unit)?|division|asset|part|unit|component|subsidiary|vertical|franchise|entity)\b/i.test(cell.raw)) {
          candName = c;
        }
      }
      if (looksLikeNonSotp && !hasSotpBanner) continue;
      const rSet = new Set([...candRoles.values()].map((v) => v.role));
      const hasSotpSig =
        rSet.has("IMPLIED_EV") &&
        (rSet.has("MULTIPLE") || rSet.has("METRIC")) &&
        (candName !== undefined || hasSotpBanner || rSet.has("METHODOLOGY") || rSet.has("EV_SHARE_PCT"));
      if (hasSotpSig && candRoles.size >= 2) {
        hdrRow = r;
        roleByCol = candRoles;
        metricCols = candMetricCols;
        evCols = candEvCols;
        multCols = candMultCols;
        nameCol = candName;
        firstRoleCol = candFirst;
        break;
      }
    }

    if (hdrRow === -1) continue;

    const warnings: string[] = [];

    // RT120-19: When multiple METRIC columns exist (e.g. NTM Revenue + NTM EBITDA), prefer EBITDA/EBIT/FCF/NOI over Revenue!
    if (metricCols.length > 1) {
      const prefMetric = metricCols.find((m) => /\b(?:ebitda|ebit|fcf|noi|operating\s+income)\b/i.test(m.headerText)) ?? metricCols[0]!;
      for (const [colIdx, info] of [...roleByCol.entries()]) {
        if (info.role === "METRIC") roleByCol.delete(colIdx);
      }
      roleByCol.set(prefMetric.col, { role: "METRIC", headerText: prefMetric.headerText, scale: prefMetric.scale });
    }

    // RT120-20: When multiple EV / Multiple range columns exist (Low / Mid / High), prefer Mid/Midpoint/Base and warn about skipped range columns!
    if (evCols.length > 1) {
      const prefEv = evCols.find((e) => /\b(?:mid|midpoint|base|central|median)\b/i.test(e.headerText)) ?? evCols[0]!;
      for (const [colIdx, info] of [...roleByCol.entries()]) {
        if (info.role === "IMPLIED_EV") roleByCol.delete(colIdx);
      }
      roleByCol.set(prefEv.col, { role: "IMPLIED_EV", headerText: prefEv.headerText, scale: prefEv.scale });
      const skipped = evCols.filter((e) => e.col !== prefEv.col).map((e) => `"${e.headerText}"`).join(", ");
      warnings.push(`Multiple SOTP EV range columns detected on "${sheet.name}"; audited "${prefEv.headerText}" (skipped: ${skipped}).`);
    }
    if (multCols.length > 1) {
      const prefMult = multCols.find((m) => /\b(?:mid|midpoint|base|central|median)\b/i.test(m.headerText)) ?? multCols[0]!;
      for (const [colIdx, info] of [...roleByCol.entries()]) {
        if (info.role === "MULTIPLE") roleByCol.delete(colIdx);
      }
      roleByCol.set(prefMult.col, { role: "MULTIPLE", headerText: prefMult.headerText, scale: prefMult.scale });
    }

    const hdrRowMap = grid.get(hdrRow);
    const evColIdx = [...roleByCol.entries()].find(([, v]) => v.role === "IMPLIED_EV")?.at(0) as number | undefined;
    const evColScale = evColIdx !== undefined ? (roleByCol.get(evColIdx)?.scale ?? sheetScale) : sheetScale;

    const segments: RawSotpSegment[] = [];
    const bridge: ParsedSotpData["bridge"] = {};
    const bridgeAdditive: ParsedSotpData["bridgeAdditive"] = {};
    const formulaErrors: ParsedSotpData["formulaErrors"] = [];
    let inBridgeSection = false;

    for (let r = hdrRow + 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm || rm.size === 0) continue;

      let rowLabel = "";
      let labelColIdx: number | undefined = nameCol;
      if (nameCol !== undefined) {
        const nc = rm.get(nameCol);
        if (nc?.err) {
          formulaErrors.push({
            segment: `Row ${r}`,
            colLabel: "Segment",
            raw: nc.errRaw || nc.raw || "#ERR!",
            ref: { sheet: sheet.name, address: nc.addr, label: `Row ${r} — Segment` },
          });
          rowLabel = `Row ${r}`;
        } else if (nc?.raw.trim() && nc.num === undefined && !isErrorToken(nc.raw)) {
          rowLabel = nc.raw.trim();
        }
      }
      // RT120-27: Also capture error tokens in nameCol-less fallback loop!
      if (!rowLabel) {
        for (let lc = 1; lc < firstRoleCol; lc++) {
          const c = rm.get(lc);
          if (!c) continue;
          if (c.err) {
            formulaErrors.push({
              segment: `Row ${r}`,
              colLabel: "Segment",
              raw: c.errRaw || c.raw || "#ERR!",
              ref: { sheet: sheet.name, address: c.addr, label: `Row ${r} — Segment` },
            });
            rowLabel = `Row ${r}`;
            labelColIdx = lc;
            break;
          }
          if (c.raw.trim() && c.num === undefined && !isErrorToken(c.raw)) {
            rowLabel = c.raw.trim();
            labelColIdx = lc;
            break;
          }
        }
      }
      if (!rowLabel) continue;

      // Scan ALL cells in this row for formula errors & STALE_CACHE!
      let hasAnyData = false;
      for (let colIdx = 1; colIdx <= maxCol; colIdx++) {
        const vc = rm.get(colIdx);
        if (!vc) continue;
        const colHdr = roleByCol.get(colIdx)?.headerText ?? hdrRowMap?.get(colIdx)?.raw.trim() ?? `Col ${colIdx}`;
        if (vc.err && colIdx !== labelColIdx) {
          hasAnyData = true;
          formulaErrors.push({
            segment: rowLabel,
            colLabel: colHdr,
            raw: vc.errRaw || vc.raw || "#ERR!",
            ref: { sheet: sheet.name, address: vc.addr, label: `${rowLabel} — ${colHdr}` },
          });
        } else if (vc.staleCache) {
          warnings.push(`Stale cached formula value at ${sheet.name}!${vc.addr} (${rowLabel} — ${colHdr}); audited recomputed value.`);
        }
        if (vc.num !== undefined || (vc.raw.trim() && !/^[-—–]+$/.test(vc.raw.trim()) && colIdx !== labelColIdx)) hasAnyData = true;
      }
      if (!hasAnyData) continue;

      // RT120-14: Skip operating segment subtotals BEFORE bridge check!
      if (isSubtotalSegmentName(rowLabel)) continue;

      const bridgeKey = classifyBridgeRowLabel(rowLabel, inBridgeSection);
      if (bridgeKey) {
        inBridgeSection = true;
        // RT120-15: If evColIdx cell is an error, do NOT fall back to arbitrary note/footnote columns!
        if (evColIdx !== undefined && rm.get(evColIdx)?.err) continue;

        const candidateCols: number[] = [];
        if (evColIdx !== undefined) candidateCols.push(evColIdx);
        for (let c = maxCol; c >= 1; c--) {
          if (c === labelColIdx || c === evColIdx) continue;
          const rInfo = roleByCol.get(c);
          // Skip non-money structural columns (Multiple, Stake %, EV %, Methodology) & Note/Footnote columns!
          if (rInfo && (rInfo.role === "MULTIPLE" || rInfo.role === "STAKE_PCT" || rInfo.role === "EV_SHARE_PCT" || rInfo.role === "METHODOLOGY")) continue;
          const hdrTxt = hdrRowMap?.get(c)?.raw ?? "";
          if (/\b(?:note|footnote|ref|source|id|#)\b/i.test(hdrTxt)) continue;
          candidateCols.push(c);
        }

        const valKind: "MONEY" | "PCT" | "PRICE" | "SHARES" =
          bridgeKey === "IMPLIED_UPSIDE_PCT" || bridgeKey === "CONGLOMERATE_DISCOUNT_PCT"
            ? "PCT"
            : bridgeKey === "IMPLIED_NAV_PER_SHARE" || bridgeKey === "CURRENT_SHARE_PRICE"
              ? "PRICE"
              : bridgeKey === "FD_SHARES"
                ? "SHARES"
                : "MONEY";

        for (const cIdx of candidateCols) {
          const vc = rm.get(cIdx);
          if (!vc || vc.err) continue;
          const ref: SotpAuditRef = { sheet: sheet.name, address: vc.addr, label: rowLabel };
          const rowScale =
            valKind === "MONEY"
              ? (detectScale(rowLabel) ?? evColScale)
              : valKind === "SHARES"
                ? detectShareRowScale(rowLabel, bannerShareScale)
                : 1;
          let parsedEntry: BridgeEntry | undefined;
          if (vc.num !== undefined) {
            if (valKind === "PCT") {
              // RT120-08: Only treat unformatted numbers with |v| < 1.0 as decimal fractions (so 1.5 stays 1.5%, never 150%!)
              const v = vc.isPctFmt ? vc.num * 100 : Math.abs(vc.num) < 1.0 ? vc.num * 100 : vc.num;
              parsedEntry = { value: v, rawNum: vc.num, explicitPct: vc.isPctFmt, label: rowLabel, ref };
            } else {
              const scaled = vc.inlineSuffixScaled ? vc.num : vc.num * rowScale;
              parsedEntry = { value: scaled, rawNum: vc.num, explicitPct: false, label: rowLabel, ref };
            }
          } else {
            const pt = parseSotpNumber(vc.raw, valKind);
            if (pt) {
              if (valKind === "PCT") {
                const v = pt.isPct ? pt.value : Math.abs(pt.value) < 1.0 ? pt.value * 100 : pt.value;
                parsedEntry = { value: v, rawNum: pt.value, explicitPct: pt.isPct, label: rowLabel, ref };
              } else {
                const scaled = pt.hasInlineMult ? pt.value : pt.value * rowScale;
                parsedEntry = { value: scaled, rawNum: pt.value, explicitPct: false, label: rowLabel, ref };
              }
            }
          }
          if (parsedEntry) {
            // RT120-11: Accumulate additive bridge buckets (Short-Term + Long-Term Debt, Pension + Leases, Cash + Marketable Sec)!
            if (ADDITIVE_BRIDGE_KEYS.has(bridgeKey)) {
              if (!bridgeAdditive[bridgeKey]) bridgeAdditive[bridgeKey] = [];
              bridgeAdditive[bridgeKey]!.push(parsedEntry);
            }
            bridge[bridgeKey] = parsedEntry;
            break;
          }
        }
        continue;
      }

      if (inBridgeSection) continue;
      if (isWaterfallOrCapTableRow(rowLabel)) continue;

      const extractNum = (
        role: SotpColRole,
        numKind: "MONEY" | "MULTIPLE" | "PCT",
      ): { value: number; rawNum: number; explicitPct: boolean; ref: SotpAuditRef } | undefined => {
        for (const [colIdx, info] of roleByCol.entries()) {
          if (info.role !== role) continue;
          const vc = rm.get(colIdx);
          if (!vc || vc.err) return undefined;
          const ref: SotpAuditRef = { sheet: sheet.name, address: vc.addr, label: `${rowLabel} — ${info.headerText}` };
          const colScale = SOTP_MONEY_ROLES.has(role) ? info.scale : 1;
          if (vc.num !== undefined) {
            if (numKind === "PCT") {
              return { value: vc.isPctFmt ? vc.num * 100 : vc.num, rawNum: vc.num, explicitPct: vc.isPctFmt, ref };
            }
            return { value: vc.inlineSuffixScaled ? vc.num : vc.num * colScale, rawNum: vc.num, explicitPct: false, ref };
          }
          const pt = parseSotpNumber(vc.raw, numKind);
          if (pt) {
            if (numKind === "PCT") return { value: pt.value, rawNum: pt.value, explicitPct: pt.isPct, ref };
            return { value: pt.hasInlineMult ? pt.value : pt.value * colScale, rawNum: pt.value, explicitPct: false, ref };
          }
        }
        return undefined;
      };

      const methCol = [...roleByCol.entries()].find(([, v]) => v.role === "METHODOLOGY")?.at(0) as number | undefined;
      const methodology = methCol !== undefined ? rm.get(methCol)?.raw.trim() || undefined : undefined;

      // RT120-19: If methodology explicitly specifies Revenue/Sales and there is a Revenue metric column, use that column!
      let segMetric = extractNum("METRIC", "MONEY");
      if (methodology && /\b(?:rev(?:enue)?|sales)\b/i.test(methodology) && metricCols.length > 1) {
        const revCol = metricCols.find((mc) => /\b(?:rev(?:enue)?|sales)\b/i.test(mc.headerText));
        if (revCol) {
          const vc = rm.get(revCol.col);
          if (vc && !vc.err) {
            const ref: SotpAuditRef = { sheet: sheet.name, address: vc.addr, label: `${rowLabel} — ${revCol.headerText}` };
            if (vc.num !== undefined) {
              segMetric = { value: vc.inlineSuffixScaled ? vc.num : vc.num * revCol.scale, rawNum: vc.num, explicitPct: false, ref };
            } else {
              const pt = parseSotpNumber(vc.raw, "MONEY");
              if (pt) segMetric = { value: pt.hasInlineMult ? pt.value : pt.value * revCol.scale, rawNum: pt.value, explicitPct: false, ref };
            }
          }
        }
      }

      const segMult = extractNum("MULTIPLE", "MULTIPLE");
      const segEv = extractNum("IMPLIED_EV", "MONEY");
      if (!segMetric && !segMult && !segEv) continue;

      segments.push({
        sheetName: sheet.name,
        name: rowLabel,
        kind: classifySegmentKind(rowLabel),
        methodology,
        metric: segMetric ? { value: segMetric.value, ref: segMetric.ref } : undefined,
        multipleX: segMult ? { value: segMult.value, ref: segMult.ref } : undefined,
        stakePct: extractNum("STAKE_PCT", "PCT"),
        reportedEv: segEv ? { value: segEv.value, ref: segEv.ref } : undefined,
        evSharePct: extractNum("EV_SHARE_PCT", "PCT"),
      });
    }

    // RT120-17: Require at least 2 segments OR an explicit SOTP banner!
    if (segments.length === 0 || (segments.length < 2 && !hasSotpBanner)) continue;

    normalizeSotpPctColumn(segments.map((s) => s.stakePct), true);
    normalizeSotpPctColumn(segments.map((s) => s.evSharePct), false);

    const score = segments.length * 4 + Object.keys(bridge).length * 3 + (hasSotpBanner ? 10 : 0);
    candidates.push({
      score,
      data: {
        sheetName: sheet.name,
        currency: sheetCcy,
        moneyScale: sheetScale,
        segments,
        bridge,
        bridgeAdditive,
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
    best.warnings.push(`Multiple SOTP candidate sheets detected; audited "${best.sheetName}" (other sheets: ${others}).`);
  }
  return best;
}

/** RT120-16: Native PDF Table Extractor with full workbook parity (inBridgeSection, error checks on bridge rows, METHODOLOGY, bannerShareScale, multi-table warnings)! */
function parseSotpPdf(pdfDoc: PdfExtractionResult, overrideCcy?: string): ParsedSotpData | null {
  if (!pdfDoc.tables || pdfDoc.tables.length === 0) return null;
  const candidates: Array<{ data: ParsedSotpData; score: number }> = [];

  for (const ptbl of pdfDoc.tables) {
    const banner = `${ptbl.title ?? ""} ${ptbl.bannerText ?? ""}`;
    const hasSotpBanner = /\b(?:sotp|sum[\s-]+of[\s-]+the[\s-]+parts|conglomerate|break[\s-]*up|spin[\s-]*off|nav)\b/i.test(banner);
    if (!hasSotpBanner && /\b(?:lbo|leveraged\s+buyout|sources\s*&\s*uses|sponsor\s+moic|debt\s+schedule|cap\s+table)\b/i.test(banner)) {
      continue;
    }
    const rawScale = Number(ptbl.bannerScale ?? 1n);
    const tblScale = rawScale > 1 ? rawScale : (detectScale(banner) ?? 1);
    const bannerShareScale = detectBannerShareScale(banner);
    const tblCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();

    const roleByCol = new Map<number, { role: SotpColRole; headerText: string; scale: number }>();
    ptbl.headers.forEach((h, idx) => {
      const role = classifySotpColHeader(h);
      if (role && ![...roleByCol.values()].some((v) => v.role === role)) {
        roleByCol.set(idx, { role, headerText: h.trim(), scale: detectScale(h) ?? tblScale });
      }
    });
    const rSet = new Set([...roleByCol.values()].map((v) => v.role));
    if (!(rSet.has("IMPLIED_EV") && (rSet.has("MULTIPLE") || rSet.has("METRIC")))) continue;

    const segments: RawSotpSegment[] = [];
    const bridge: ParsedSotpData["bridge"] = {};
    const bridgeAdditive: ParsedSotpData["bridgeAdditive"] = {};
    const formulaErrors: ParsedSotpData["formulaErrors"] = [];
    const evColIdx = [...roleByCol.entries()].find(([, v]) => v.role === "IMPLIED_EV")?.at(0) as number | undefined;
    const evColScale = evColIdx !== undefined ? (roleByCol.get(evColIdx)?.scale ?? tblScale) : tblScale;
    let inBridgeSection = false;

    for (const row of ptbl.rows) {
      const name = (row.label ?? "").trim();
      if (!name || isSubtotalSegmentName(name)) continue;
      if (isErrorToken(name)) {
        formulaErrors.push({
          segment: `Row ${row.rowIndex + 1}`,
          colLabel: "Segment",
          raw: name,
          ref: { sheet: `PDF p.${ptbl.page}`, address: `R${row.rowIndex + 1}C1`, label: `Row ${row.rowIndex + 1}` },
        });
        continue;
      }

      // Scan ALL cells in the PDF row for error tokens!
      let rowHadErrOnEvCol = false;
      for (const c of row.cells) {
        if (isErrorToken(c.rawText)) {
          const colHdr = roleByCol.get(c.colIndex)?.headerText ?? ptbl.headers[c.colIndex] ?? `Col ${c.colIndex + 1}`;
          formulaErrors.push({
            segment: name,
            colLabel: colHdr,
            raw: c.rawText.trim(),
            ref: { sheet: `PDF p.${c.page}`, address: `R${c.rowIndex + 1}C${c.colIndex + 1}`, label: `${name} — ${colHdr}` },
          });
          if (c.colIndex === evColIdx) rowHadErrOnEvCol = true;
        }
      }

      const bKey = classifyBridgeRowLabel(name, inBridgeSection);
      if (bKey) {
        inBridgeSection = true;
        if (rowHadErrOnEvCol) continue;
        const cell = row.cells.find((c) => c.colIndex === evColIdx && !isErrorToken(c.rawText)) ?? row.cells.find((c) => !isErrorToken(c.rawText));
        if (cell) {
          const ref: SotpAuditRef = { sheet: `PDF p.${cell.page}`, address: `R${cell.rowIndex + 1}C${cell.colIndex + 1}`, label: name };
          const isPct = bKey === "IMPLIED_UPSIDE_PCT" || bKey === "CONGLOMERATE_DISCOUNT_PCT";
          const isPrice = bKey === "IMPLIED_NAV_PER_SHARE" || bKey === "CURRENT_SHARE_PRICE";
          const isShares = bKey === "FD_SHARES";
          let val = !isPct && !isPrice && !isShares ? Number(cell.parsed.valueMicro) / 1e6 : Number(cell.parsed.displayedValueMicro) / 1e6;
          if (!isPct && !isPrice && !isShares && cell.appliedScale === 1n && cell.scaleSource === "none") val *= detectScale(name) ?? evColScale;
          if (isShares) {
            const targetScale = detectShareRowScale(name, bannerShareScale);
            if (cell.scaleSource === "suffix") val = Number(cell.parsed.valueMicro) / 1e6;
            else val *= targetScale;
          }
          if (isPct && !cell.parsed.isPercent && Math.abs(val) < 1.0) val *= 100;
          if (Number.isFinite(val)) {
            const entry: BridgeEntry = { value: val, rawNum: val, explicitPct: cell.parsed.isPercent, label: name, ref };
            if (ADDITIVE_BRIDGE_KEYS.has(bKey)) {
              if (!bridgeAdditive[bKey]) bridgeAdditive[bKey] = [];
              bridgeAdditive[bKey]!.push(entry);
            }
            bridge[bKey] = entry;
          }
        }
        continue;
      }

      if (inBridgeSection) continue;
      if (isWaterfallOrCapTableRow(name)) continue;

      const getVal = (role: SotpColRole) => {
        for (const c of row.cells) {
          const info = roleByCol.get(c.colIndex);
          if (!info || info.role !== role) continue;
          if (isErrorToken(c.rawText)) return undefined;
          const ref: SotpAuditRef = { sheet: `PDF p.${c.page}`, address: `R${c.rowIndex + 1}C${c.colIndex + 1}`, label: `${name} — ${info.headerText}` };
          if (SOTP_MONEY_ROLES.has(role) && (c.parsed.isPercent || /[x×]\s*$/i.test(c.rawText.trim()))) return undefined;
          let val = SOTP_MONEY_ROLES.has(role) ? Number(c.parsed.valueMicro) / 1e6 : Number(c.parsed.displayedValueMicro) / 1e6;
          if (SOTP_MONEY_ROLES.has(role) && c.appliedScale === 1n && info.scale > 1 && c.scaleSource === "none") val *= info.scale;
          if (Number.isFinite(val)) return { value: val, rawNum: val, explicitPct: c.parsed.isPercent, ref };
        }
        return undefined;
      };

      const methCell = row.cells.find((c) => roleByCol.get(c.colIndex)?.role === "METHODOLOGY");
      const segMetric = getVal("METRIC");
      const segMult = getVal("MULTIPLE");
      const segEv = getVal("IMPLIED_EV");
      if (!segMetric && !segMult && !segEv) continue;

      segments.push({
        sheetName: ptbl.title || `PDF p.${ptbl.page}`,
        name,
        kind: classifySegmentKind(name),
        methodology: methCell?.rawText.trim() || undefined,
        metric: segMetric ? { value: segMetric.value, ref: segMetric.ref } : undefined,
        multipleX: segMult ? { value: segMult.value, ref: segMult.ref } : undefined,
        stakePct: getVal("STAKE_PCT"),
        reportedEv: segEv ? { value: segEv.value, ref: segEv.ref } : undefined,
        evSharePct: getVal("EV_SHARE_PCT"),
      });
    }

    if (segments.length === 0 || (segments.length < 2 && !hasSotpBanner)) continue;
    normalizeSotpPctColumn(segments.map((s) => s.stakePct), true);
    normalizeSotpPctColumn(segments.map((s) => s.evSharePct), false);

    const score = segments.length * 4 + Object.keys(bridge).length * 3 + (hasSotpBanner ? 10 : 0);
    candidates.push({
      score,
      data: {
        sheetName: ptbl.title || `PDF p.${ptbl.page}`,
        currency: tblCcy,
        moneyScale: tblScale,
        segments,
        bridge,
        bridgeAdditive,
        formulaErrors,
        warnings: [],
      },
    });
  }

  if (candidates.length === 0) return null;
  candidates.sort((a, b) => b.score - a.score);
  const best = candidates[0]!.data;
  if (candidates.length > 1) {
    const others = candidates.slice(1).map((c) => `"${c.data.sheetName}"`).join(", ");
    best.warnings.push(`Multiple SOTP candidate PDF tables detected; audited "${best.sheetName}" (other tables: ${others}).`);
  }
  return best;
}

function scoreToSotpGrade(score: number): SotpAuditMetrics["sotpGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runSotpValuationAudit(
  input: SotpAuditInput,
  options: SotpAuditOptions = {},
): SotpValuationReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "sotp_valuation.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const optWarnings: string[] = [];

  let optSharePrice: number | undefined;
  if (options.currentSharePrice !== undefined) {
    if (Number.isFinite(options.currentSharePrice) && options.currentSharePrice > 0) optSharePrice = options.currentSharePrice;
    else optWarnings.push(`Ignored invalid non-positive currentSharePrice override (${String(options.currentSharePrice)}).`);
  }
  let optShares: number | undefined;
  if (options.fullyDilutedShares !== undefined) {
    if (Number.isFinite(options.fullyDilutedShares) && options.fullyDilutedShares > 0) optShares = options.fullyDilutedShares;
    else optWarnings.push(`Ignored invalid non-positive fullyDilutedShares override (${String(options.fullyDilutedShares)}).`);
  }

  const parsed =
    (input.xlsxModel ? parseSotpWorkbook(input.xlsxModel, options.currency) : null) ??
    (input.pdfDoc ? parseSotpPdf(input.pdfDoc, options.currency) : null);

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
        operatingSegmentCount: 0,
        hasCorporateDrag: false,
        sotpScore: 0,
        sotpGrade: "N/A",
      },
      segments: [],
      checks: [],
      warnings: [...optWarnings, "No Sum-of-the-Parts (SOTP) Conglomerate Valuation & Equity Bridge table detected."],
    };
  }

  const ccy = parsed.currency;
  const warnings = [...optWarnings, ...parsed.warnings];
  const checks: SotpAuditCheck[] = [];
  let seq = 1;
  const pushCheck = (c: Omit<SotpAuditCheck, "id" | "currency">) => {
    checks.push({ id: `SOTP-${seq++}`, currency: ccy, ...c });
  };

  let operatingEvSum = 0;
  let corporateDragEvSum = 0;
  let nonOperatingEvSum = 0;
  const snapshots: SotpSegmentSnapshot[] = [];

  for (const s of parsed.segments) {
    const stakePct = s.stakePct?.value ?? 100;
    const stakeFrac = stakePct / 100;
    // RT120-06: Handle positive Corporate Overhead expense metric paired with positive multiple & negative Reported EV!
    const isPosCorpExpense =
      s.kind === "CORPORATE_DRAG" &&
      s.metric !== undefined &&
      s.multipleX !== undefined &&
      s.metric.value > 0 &&
      s.multipleX.value > 0 &&
      (s.reportedEv?.value ?? 0) < 0;
    const impliedEv =
      s.metric !== undefined && s.multipleX !== undefined
        ? (isPosCorpExpense ? -Math.abs(s.metric.value * s.multipleX.value * stakeFrac) : s.metric.value * s.multipleX.value * stakeFrac)
        : s.reportedEv?.value;
    const effEv = s.reportedEv?.value ?? impliedEv ?? 0;

    if (s.kind === "CORPORATE_DRAG") corporateDragEvSum += effEv;
    else if (s.kind === "NON_OPERATING") nonOperatingEvSum += effEv;
    else operatingEvSum += effEv;

    snapshots.push({
      sheetName: s.sheetName,
      currency: ccy,
      name: s.name,
      kind: s.kind,
      methodology: s.methodology,
      metricValue: s.metric?.value,
      appliedMultipleX: s.multipleX?.value,
      ownershipStakePct: stakePct,
      reportedEv: s.reportedEv?.value,
      impliedEv,
    });
  }

  const computedGrossSotpEv = operatingEvSum + corporateDragEvSum + nonOperatingEvSum;
  const reportedGrossSotpEv = parsed.bridge.TOTAL_SOTP_EV?.value;
  const anchorEv = Math.max(1, Math.abs(reportedGrossSotpEv ?? computedGrossSotpEv));

  const defaultTol = Math.max(100, parsed.moneyScale * 0.0005);
  const floatEpsFloor = Math.max(1e-6, anchorEv * 1e-9);
  const tol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(floatEpsFloor, options.materiality)
      : defaultTol;

  for (const snap of snapshots) {
    const ev = snap.reportedEv ?? snap.impliedEv;
    if (ev !== undefined && Math.abs(computedGrossSotpEv) > 1e-6) {
      snap.evShareOfGrossPct = (ev / computedGrossSotpEv) * 100;
    }
  }

  // 0. Formula Error Checks
  for (const fe of parsed.formulaErrors) {
    pushCheck({
      kind: "SOTP_EVAL_ERROR",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      segmentName: fe.segment,
      title: `Formula Error in ${fe.segment} (${fe.colLabel})`,
      detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluates to ${fe.raw}.`,
      unit: "MONEY",
      refs: [fe.ref],
    });
  }

  // 1. Per-Segment Valuation Proof: Metric × Multiple × Stake % === Stated Segment EV!
  parsed.segments.forEach((s, idx) => {
    const snap = snapshots[idx]!;
    // RT120-23: Validate ownership stake % bounds [0%, 100%]!
    if (snap.ownershipStakePct < 0 || snap.ownershipStakePct > 100.01) {
      pushCheck({
        kind: "SOTP_CONCENTRATION_WATCH",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        segmentName: s.name,
        title: `${s.name} — Out-of-Range Ownership Stake (${snap.ownershipStakePct.toFixed(1)}%)`,
        detail: `${s.name} reports an ownership stake of ${snap.ownershipStakePct.toFixed(1)}% outside [0%, 100%]; verify stake % convention.`,
        expectedValue: 100,
        actualValue: snap.ownershipStakePct,
        variance: snap.ownershipStakePct - 100,
        unit: "PCT",
        refs: s.stakePct ? [s.stakePct.ref] : [],
      });
    }

    if (s.metric && s.multipleX && s.reportedEv && snap.impliedEv !== undefined) {
      const expectedEv = snap.impliedEv;
      const diff = s.reportedEv.value - expectedEv;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "SOTP_SEGMENT_VALUATION",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "CRITICAL",
        sheetName: parsed.sheetName,
        segmentName: s.name,
        title: `${s.name} — Segment EV Proof (${s.multipleX.value.toFixed(1)}× Multiple${snap.ownershipStakePct < 99.95 ? ` · ${snap.ownershipStakePct.toFixed(1)}% Stake` : ""})`,
        detail: `${formatSotpMoney(s.metric.value, ccy)} × ${s.multipleX.value.toFixed(2)}×${snap.ownershipStakePct < 99.95 ? ` × ${snap.ownershipStakePct.toFixed(1)}%` : ""} = ${formatSotpMoney(expectedEv, ccy)} vs Reported EV ${formatSotpMoney(s.reportedEv.value, ccy)} (var ${formatSotpMoney(diff, ccy)}).`,
        expectedValue: expectedEv,
        actualValue: s.reportedEv.value,
        variance: diff,
        unit: "MONEY",
        refs: [s.metric.ref, s.multipleX.ref, ...(s.stakePct ? [s.stakePct.ref] : []), s.reportedEv.ref],
      });
    }

    if (s.evSharePct && snap.evShareOfGrossPct !== undefined && Math.abs(computedGrossSotpEv) > 1e-6) {
      const diff = s.evSharePct.value - snap.evShareOfGrossPct;
      const ok = Math.abs(diff) <= 0.25;
      pushCheck({
        kind: "SOTP_GROSS_EV_FOOTING",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: parsed.sheetName,
        segmentName: s.name,
        title: `${s.name} — Segment % of Gross SOTP EV`,
        detail: `Segment EV share = ${snap.evShareOfGrossPct.toFixed(1)}% vs Reported ${s.evSharePct.value.toFixed(1)}% (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)} pp).`,
        expectedValue: snap.evShareOfGrossPct,
        actualValue: s.evSharePct.value,
        variance: diff,
        unit: "PCT",
        refs: [s.evSharePct.ref, ...(s.reportedEv ? [s.reportedEv.ref] : [])],
      });
    }

    if (s.kind === "OPERATING" && s.metric && s.metric.value < 0 && s.multipleX && s.multipleX.value > 0) {
      pushCheck({
        kind: "SOTP_CONCENTRATION_WATCH",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        segmentName: s.name,
        title: `${s.name} — Negative Operating Metric Valued on Positive Multiple`,
        detail: `${s.name} has negative operating metric (${formatSotpMoney(s.metric.value, ccy)}) multiplied by ${s.multipleX.value.toFixed(1)}×, producing negative segment EV instead of Revenue/DCF floor valuation.`,
        expectedValue: 0,
        actualValue: s.reportedEv?.value ?? snap.impliedEv,
        unit: "MONEY",
        refs: [s.metric.ref, s.multipleX.ref],
      });
    }

    if (s.kind === "CORPORATE_DRAG" && (s.reportedEv?.value ?? snap.impliedEv ?? 0) > tol) {
      pushCheck({
        kind: "SOTP_CONCENTRATION_WATCH",
        status: "FAIL",
        severity: "CRITICAL",
        sheetName: parsed.sheetName,
        segmentName: s.name,
        title: `${s.name} — Corporate Overhead Drag Added as Positive Value`,
        detail: `Unallocated corporate overhead (${formatSotpMoney(s.reportedEv?.value ?? snap.impliedEv ?? 0, ccy)}) has a positive sign instead of deducting capitalized corporate expense from SOTP EV.`,
        expectedValue: -(s.reportedEv?.value ?? snap.impliedEv ?? 0),
        actualValue: s.reportedEv?.value ?? snap.impliedEv ?? 0,
        unit: "MONEY",
        refs: [...(s.reportedEv ? [s.reportedEv.ref] : []), ...(s.metric ? [s.metric.ref] : [])],
      });
    }
  });

  // RT120-21: Explicit % of EV column sum === 100.0% footing check when all segments carry evSharePct!
  if (parsed.segments.length >= 2 && parsed.segments.every((s) => s.evSharePct !== undefined)) {
    const sumEvPct = parsed.segments.reduce((a, s) => a + (s.evSharePct?.value ?? 0), 0);
    const diff = sumEvPct - 100;
    const ok = Math.abs(diff) <= 0.5;
    if (!ok) {
      pushCheck({
        kind: "SOTP_GROSS_EV_FOOTING",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        segmentName: "Consolidated SOTP EV",
        title: "Segment % of EV Column Footing (Must Sum to 100.0%)",
        detail: `Sum of reported segment EV weights = ${sumEvPct.toFixed(1)}% vs 100.0% (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)} pp).`,
        expectedValue: 100,
        actualValue: sumEvPct,
        variance: diff,
        unit: "PCT",
        refs: parsed.segments.map((s) => s.evSharePct!.ref),
      });
    }
  }

  // 2. Consolidated Gross SOTP EV Footing
  if (parsed.bridge.TOTAL_SOTP_EV) {
    const diff = parsed.bridge.TOTAL_SOTP_EV.value - computedGrossSotpEv;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "SOTP_GROSS_EV_FOOTING",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      segmentName: "Consolidated SOTP EV",
      title: "Consolidated Sum-of-the-Parts Enterprise Value Footing",
      detail: `Sum of segments + corporate drag + non-operating assets (${formatSotpMoney(computedGrossSotpEv, ccy)}) vs Stated SOTP EV (${formatSotpMoney(parsed.bridge.TOTAL_SOTP_EV.value, ccy)}); variance ${formatSotpMoney(diff, ccy)}.`,
      expectedValue: computedGrossSotpEv,
      actualValue: parsed.bridge.TOTAL_SOTP_EV.value,
      variance: diff,
      unit: "MONEY",
      refs: [parsed.bridge.TOTAL_SOTP_EV.ref, ...parsed.segments.filter((s) => s.reportedEv).map((s) => s.reportedEv!.ref)],
    });
  }

  // 3. EV-to-Equity Value (NAV) Bridge Proof (RT120-02, RT120-03, RT120-11, RT120-12, RT120-13)!
  const effectiveGrossEv = reportedGrossSotpEv ?? computedGrossSotpEv;
  const b = parsed.bridge;
  const ba = parsed.bridgeAdditive;

  const sumBucketAbs = (key: SotpBridgeKey) => (ba[key] ?? []).reduce((a, e) => a + Math.abs(e.value), 0);
  const bucketRefs = (key: SotpBridgeKey) => (ba[key] ?? []).map((e) => e.ref);

  const totalDebtMag = sumBucketAbs("TOTAL_DEBT");
  const totalCashMag = sumBucketAbs("CASH");
  const hasDebtOrCash = (ba.TOTAL_DEBT?.length ?? 0) > 0 || (ba.CASH?.length ?? 0) > 0;

  // RT120-02 + RT120-03: Sign-exact Net Debt / Net Cash interpretation:
  // - "Less: Net Debt" with -1200 (Excel =SUM bridge) -> deducts +1200 (`Math.abs`)!
  // - Bare "Net Debt" with -200 (genuine Net Cash!) -> keeps signed `-200` (adds +200 to EV)!
  // - "Net Cash" -> reduces net claims (adds to EV)!
  let effectiveNetDebtClaim: number | undefined;
  if (b.NET_DEBT !== undefined) {
    const labelHasLess = /\b(?:less|minus)\b|\(-\)/i.test(b.NET_DEBT.label);
    effectiveNetDebtClaim = labelHasLess ? Math.abs(b.NET_DEBT.value) : b.NET_DEBT.value;
  } else if (b.NET_CASH !== undefined) {
    const labelHasLess = /\b(?:less|minus)\b|\(-\)/i.test(b.NET_CASH.label);
    effectiveNetDebtClaim = labelHasLess ? Math.abs(b.NET_CASH.value) : -Math.abs(b.NET_CASH.value);
  }

  // RT120-12: Reconcile Net Debt === Total Debt - Cash when BOTH appear in the bridge!
  if (b.NET_DEBT !== undefined && effectiveNetDebtClaim !== undefined && hasDebtOrCash) {
    const impliedNetDebt = totalDebtMag - totalCashMag;
    const ndDiff = effectiveNetDebtClaim - impliedNetDebt;
    const ok = Math.abs(ndDiff) <= tol;
    pushCheck({
      kind: "SOTP_EQUITY_BRIDGE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      segmentName: "Net Debt Bridge",
      title: "Net Debt Reconciliation (Total Debt − Cash === Stated Net Debt)",
      detail: `Total Debt (${formatSotpMoney(totalDebtMag, ccy)}) − Cash (${formatSotpMoney(totalCashMag, ccy)}) = ${formatSotpMoney(impliedNetDebt, ccy)} vs Stated Net Debt ${formatSotpMoney(effectiveNetDebtClaim, ccy)} (var ${formatSotpMoney(ndDiff, ccy)}).`,
      expectedValue: impliedNetDebt,
      actualValue: effectiveNetDebtClaim,
      variance: ndDiff,
      unit: "MONEY",
      refs: [...bucketRefs("TOTAL_DEBT"), ...bucketRefs("CASH"), b.NET_DEBT.ref],
    });
  }

  const hasBridgeItems =
    b.NET_DEBT !== undefined ||
    b.NET_CASH !== undefined ||
    hasDebtOrCash ||
    (ba.PREFERRED_STOCK?.length ?? 0) > 0 ||
    (ba.MINORITY_INTEREST?.length ?? 0) > 0 ||
    (ba.PENSION_LEASES?.length ?? 0) > 0 ||
    (ba.TAX_LEAKAGE_FRICTION?.length ?? 0) > 0;

  let netDebtAndClaims: number | undefined;
  let computedEquityValue: number | undefined;

  if (hasBridgeItems) {
    let claims = 0;
    if (effectiveNetDebtClaim !== undefined) {
      claims += effectiveNetDebtClaim;
    } else {
      claims += totalDebtMag;
      claims -= totalCashMag;
    }
    claims += sumBucketAbs("PREFERRED_STOCK");
    claims += sumBucketAbs("MINORITY_INTEREST");
    claims += sumBucketAbs("PENSION_LEASES");
    claims += sumBucketAbs("TAX_LEAKAGE_FRICTION");
    netDebtAndClaims = claims;
    computedEquityValue = effectiveGrossEv - claims;
  }

  if (b.IMPLIED_EQUITY_VALUE && computedEquityValue !== undefined) {
    const diff = b.IMPLIED_EQUITY_VALUE.value - computedEquityValue;
    const ok = Math.abs(diff) <= tol;
    const bridgeRefs: SotpAuditRef[] = [
      ...(b.TOTAL_SOTP_EV ? [b.TOTAL_SOTP_EV.ref] : []),
      ...(b.NET_DEBT ? [b.NET_DEBT.ref] : []),
      ...(b.NET_CASH ? [b.NET_CASH.ref] : []),
      ...bucketRefs("TOTAL_DEBT"),
      ...bucketRefs("CASH"),
      ...bucketRefs("PREFERRED_STOCK"),
      ...bucketRefs("MINORITY_INTEREST"),
      ...bucketRefs("PENSION_LEASES"),
      ...bucketRefs("TAX_LEAKAGE_FRICTION"),
      b.IMPLIED_EQUITY_VALUE.ref,
    ];
    pushCheck({
      kind: "SOTP_EQUITY_BRIDGE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      segmentName: "EV-to-Equity Bridge",
      title: "SOTP Enterprise Value to Implied Equity Value (NAV) Bridge",
      detail: `SOTP EV (${formatSotpMoney(effectiveGrossEv, ccy)}) − Net Debt & Claims (${formatSotpMoney(netDebtAndClaims!, ccy)}) = ${formatSotpMoney(computedEquityValue, ccy)} vs Reported Equity Value ${formatSotpMoney(b.IMPLIED_EQUITY_VALUE.value, ccy)} (var ${formatSotpMoney(diff, ccy)}).`,
      expectedValue: computedEquityValue,
      actualValue: b.IMPLIED_EQUITY_VALUE.value,
      variance: diff,
      unit: "MONEY",
      refs: bridgeRefs,
    });
  }

  // 4. Implied SOTP Per-Share Value (NAV/Sh), Upside/Downside % & Conglomerate / HoldCo Discount %!
  const effectiveEquityValue = b.IMPLIED_EQUITY_VALUE?.value ?? computedEquityValue;
  const fdShares = optShares ?? b.FD_SHARES?.value;
  const computedNavPerShare =
    effectiveEquityValue !== undefined && fdShares !== undefined && fdShares > 0
      ? effectiveEquityValue / fdShares
      : undefined;

  if (b.IMPLIED_NAV_PER_SHARE && computedNavPerShare !== undefined) {
    const diff = b.IMPLIED_NAV_PER_SHARE.value - computedNavPerShare;
    const priceTol = Math.max(0.01, 0.005 * Math.abs(computedNavPerShare));
    const ok = Math.abs(diff) <= priceTol;
    pushCheck({
      kind: "SOTP_PER_SHARE_AND_DISCOUNT",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      segmentName: "Per-Share NAV",
      title: "Implied SOTP Value Per Share (Equity Value ÷ FD Shares)",
      detail: `${formatSotpMoney(effectiveEquityValue!, ccy)} ÷ ${fdShares!.toLocaleString("en-US")} shares = ${formatSotpPrice(computedNavPerShare, ccy)} vs Reported ${formatSotpPrice(b.IMPLIED_NAV_PER_SHARE.value, ccy)}.`,
      expectedValue: computedNavPerShare,
      actualValue: b.IMPLIED_NAV_PER_SHARE.value,
      variance: diff,
      unit: "PRICE",
      refs: [
        ...(b.IMPLIED_EQUITY_VALUE ? [b.IMPLIED_EQUITY_VALUE.ref] : []),
        ...(b.FD_SHARES ? [b.FD_SHARES.ref] : []),
        b.IMPLIED_NAV_PER_SHARE.ref,
      ],
    });
  }

  const effectiveNavPerShare = b.IMPLIED_NAV_PER_SHARE?.value ?? computedNavPerShare;
  const currentPrice = optSharePrice ?? b.CURRENT_SHARE_PRICE?.value;
  const currentMktCap = b.CURRENT_MARKET_CAP?.value;

  // RT120-22: Compute upside & HoldCo discount from Current Share Price OR Current Market Cap!
  const computedUpsidePct =
    effectiveNavPerShare !== undefined && currentPrice !== undefined && currentPrice > 0
      ? ((effectiveNavPerShare / currentPrice) - 1) * 100
      : effectiveEquityValue !== undefined && currentMktCap !== undefined && currentMktCap > 0
        ? ((effectiveEquityValue / currentMktCap) - 1) * 100
        : undefined;

  const computedDiscountPct =
    effectiveNavPerShare !== undefined && effectiveNavPerShare > 0 && currentPrice !== undefined && currentPrice > 0
      ? (1 - currentPrice / effectiveNavPerShare) * 100
      : effectiveEquityValue !== undefined && effectiveEquityValue > 0 && currentMktCap !== undefined && currentMktCap > 0
        ? (1 - currentMktCap / effectiveEquityValue) * 100
        : undefined;

  if (b.IMPLIED_UPSIDE_PCT && computedUpsidePct !== undefined) {
    const diff = b.IMPLIED_UPSIDE_PCT.value - computedUpsidePct;
    const ok = Math.abs(diff) <= 0.25;
    pushCheck({
      kind: "SOTP_PER_SHARE_AND_DISCOUNT",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      segmentName: "Implied Upside",
      title: "Implied Upside / (Downside) % vs Current Valuation",
      detail: `Computed Implied Upside = ${computedUpsidePct.toFixed(1)}% vs Reported ${b.IMPLIED_UPSIDE_PCT.value.toFixed(1)}% (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)} pp).`,
      expectedValue: computedUpsidePct,
      actualValue: b.IMPLIED_UPSIDE_PCT.value,
      variance: diff,
      unit: "PCT",
      refs: [
        b.IMPLIED_UPSIDE_PCT.ref,
        ...(b.IMPLIED_NAV_PER_SHARE ? [b.IMPLIED_NAV_PER_SHARE.ref] : []),
        ...(b.CURRENT_SHARE_PRICE ? [b.CURRENT_SHARE_PRICE.ref] : b.CURRENT_MARKET_CAP ? [b.CURRENT_MARKET_CAP.ref] : []),
      ],
    });
  }

  if (b.CONGLOMERATE_DISCOUNT_PCT) {
    if (computedDiscountPct !== undefined) {
      const diff = b.CONGLOMERATE_DISCOUNT_PCT.value - computedDiscountPct;
      const ok = Math.abs(diff) <= 0.25;
      pushCheck({
        kind: "SOTP_PER_SHARE_AND_DISCOUNT",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: parsed.sheetName,
        segmentName: "HoldCo Discount",
        title: "Conglomerate / HoldCo Discount % to SOTP NAV",
        detail: `Computed HoldCo Discount = ${computedDiscountPct.toFixed(1)}% vs Reported ${b.CONGLOMERATE_DISCOUNT_PCT.value.toFixed(1)}% (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)} pp).`,
        expectedValue: computedDiscountPct,
        actualValue: b.CONGLOMERATE_DISCOUNT_PCT.value,
        variance: diff,
        unit: "PCT",
        refs: [
          b.CONGLOMERATE_DISCOUNT_PCT.ref,
          ...(b.IMPLIED_NAV_PER_SHARE ? [b.IMPLIED_NAV_PER_SHARE.ref] : []),
          ...(b.CURRENT_SHARE_PRICE ? [b.CURRENT_SHARE_PRICE.ref] : b.CURRENT_MARKET_CAP ? [b.CURRENT_MARKET_CAP.ref] : []),
        ],
      });
    } else if ((effectiveNavPerShare !== undefined && effectiveNavPerShare <= 0) || (effectiveEquityValue !== undefined && effectiveEquityValue <= 0)) {
      // RT120-22: Warn explicitly when HoldCo discount is reported on negative/zero NAV!
      pushCheck({
        kind: "SOTP_CONCENTRATION_WATCH",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        segmentName: "HoldCo Discount",
        title: "HoldCo Discount N/M on Zero or Negative Implied Equity NAV",
        detail: `Conglomerate Discount (${b.CONGLOMERATE_DISCOUNT_PCT.value.toFixed(1)}%) is not meaningful because implied SOTP Equity Value / NAV is non-positive (distressed balance sheet).`,
        actualValue: b.CONGLOMERATE_DISCOUNT_PCT.value,
        unit: "PCT",
        refs: [b.CONGLOMERATE_DISCOUNT_PCT.ref],
      });
    }
  }

  // 5. Institutional Risk & Concentration Watches!
  const hasCorpDrag = snapshots.some((s) => s.kind === "CORPORATE_DRAG");
  const corpDragPctOfOpEv =
    hasCorpDrag && operatingEvSum > 0 && corporateDragEvSum < 0
      ? (Math.abs(corporateDragEvSum) / operatingEvSum) * 100
      : undefined;

  if (corpDragPctOfOpEv !== undefined && corpDragPctOfOpEv > 15) {
    pushCheck({
      kind: "SOTP_CONCENTRATION_WATCH",
      status: "WARNING",
      severity: "MEDIUM",
      sheetName: parsed.sheetName,
      segmentName: "Corporate Overhead",
      title: `Elevated Corporate Overhead Drag (${corpDragPctOfOpEv.toFixed(1)}% of Operating EV)`,
      detail: `Capitalized corporate overhead (${formatSotpMoney(corporateDragEvSum, ccy)}) erodes ${corpDragPctOfOpEv.toFixed(1)}% of Gross Operating Segment EV (${formatSotpMoney(operatingEvSum, ccy)}), exceeding the 15% institutional threshold.`,
      expectedValue: 15,
      actualValue: corpDragPctOfOpEv,
      variance: corpDragPctOfOpEv - 15,
      unit: "PCT",
      refs: parsed.segments.filter((s) => s.kind === "CORPORATE_DRAG" && s.reportedEv).map((s) => s.reportedEv!.ref),
    });
  }

  // RT120-25: Track largestSegIdx directly so duplicate segment names cite the exact row!
  const operatingEntries = snapshots.map((s, idx) => ({ s, idx })).filter((x) => x.s.kind === "OPERATING");
  let largestSegSharePct: number | undefined;
  let largestSegIdx: number | undefined;
  if (operatingEntries.length >= 2 && operatingEvSum > 0) {
    for (const { s, idx } of operatingEntries) {
      const ev = s.reportedEv ?? s.impliedEv ?? 0;
      const pct = (ev / operatingEvSum) * 100;
      if (largestSegSharePct === undefined || pct > largestSegSharePct) {
        largestSegSharePct = pct;
        largestSegIdx = idx;
      }
    }
    if (largestSegSharePct !== undefined && largestSegIdx !== undefined && largestSegSharePct > 75) {
      const topRaw = parsed.segments[largestSegIdx]!;
      pushCheck({
        kind: "SOTP_CONCENTRATION_WATCH",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        segmentName: topRaw.name,
        title: `Single-Segment Concentration Warning (${largestSegSharePct.toFixed(1)}% of Operating EV)`,
        detail: `${topRaw.name} accounts for ${largestSegSharePct.toFixed(1)}% of Gross Operating EV (>75% threshold); conglomerate valuation is overwhelmingly driven by one segment.`,
        expectedValue: 75,
        actualValue: largestSegSharePct,
        variance: largestSegSharePct - 75,
        unit: "PCT",
        refs: topRaw.reportedEv ? [topRaw.reportedEv.ref] : [],
      });
    }
  }

  if (computedDiscountPct !== undefined && computedDiscountPct > 25) {
    pushCheck({
      kind: "SOTP_CONCENTRATION_WATCH",
      status: "WARNING",
      severity: "MEDIUM",
      sheetName: parsed.sheetName,
      segmentName: "HoldCo Discount",
      title: `Deep Conglomerate Discount (${computedDiscountPct.toFixed(1)}% Below SOTP NAV — Spin-Off Catalyst)`,
      detail: `Market trades at a ${computedDiscountPct.toFixed(1)}% discount to implied SOTP NAV, exceeding the 25% activist break-up / spin-off threshold.`,
      expectedValue: 25,
      actualValue: computedDiscountPct,
      variance: computedDiscountPct - 25,
      unit: "PCT",
      refs: [...(b.CURRENT_SHARE_PRICE ? [b.CURRENT_SHARE_PRICE.ref] : b.CURRENT_MARKET_CAP ? [b.CURRENT_MARKET_CAP.ref] : []), ...(b.IMPLIED_NAV_PER_SHARE ? [b.IMPLIED_NAV_PER_SHARE.ref] : [])],
    });
  } else if (computedDiscountPct !== undefined && computedDiscountPct < -20) {
    pushCheck({
      kind: "SOTP_CONCENTRATION_WATCH",
      status: "WARNING",
      severity: "MEDIUM",
      sheetName: parsed.sheetName,
      segmentName: "HoldCo Premium",
      title: `Conglomerate Valuation Premium (${Math.abs(computedDiscountPct).toFixed(1)}% Above SOTP NAV)`,
      detail: `Market valuation trades at a ${Math.abs(computedDiscountPct).toFixed(1)}% premium above implied SOTP NAV.`,
      expectedValue: 0,
      actualValue: computedDiscountPct,
      variance: computedDiscountPct,
      unit: "PCT",
      refs: [...(b.CURRENT_SHARE_PRICE ? [b.CURRENT_SHARE_PRICE.ref] : b.CURRENT_MARKET_CAP ? [b.CURRENT_MARKET_CAP.ref] : []), ...(b.IMPLIED_NAV_PER_SHARE ? [b.IMPLIED_NAV_PER_SHARE.ref] : [])],
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SotpValuationReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let penalty = 0;
  for (const c of checks) {
    if (c.status === "FAIL") penalty += c.severity === "CRITICAL" ? 20 : 12;
    else if (c.status === "WARNING") penalty += c.severity === "HIGH" ? 10 : 6;
  }
  const sotpScore = checks.length === 0 ? 0 : Math.max(0, Math.round(100 - penalty));

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency: ccy,
      operatingSegmentCount: operatingEntries.length,
      hasCorporateDrag: hasCorpDrag,
      operatingSegmentsEv: operatingEvSum,
      corporateDragEv: hasCorpDrag ? corporateDragEvSum : undefined,
      nonOperatingAssetsEv: snapshots.some((s) => s.kind === "NON_OPERATING") ? nonOperatingEvSum : undefined,
      consolidatedSotpEv: effectiveGrossEv,
      netDebtAndClaims,
      impliedEquityValue: effectiveEquityValue,
      fullyDilutedShares: fdShares,
      impliedNavPerShare: effectiveNavPerShare,
      currentSharePrice: currentPrice,
      currentMarketCap: currentMktCap,
      impliedUpsidePct: computedUpsidePct,
      conglomerateDiscountPct: computedDiscountPct,
      corporateDragPctOfOpEv: corpDragPctOfOpEv,
      largestSegmentSharePct: largestSegSharePct,
      sotpScore,
      sotpGrade: checks.length === 0 ? "N/A" : scoreToSotpGrade(sotpScore),
    },
    segments: snapshots,
    checks,
    warnings,
  };
}

export function renderSotpValuationMarkdown(
  report: SotpValuationReport,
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
  const fmt = (v: number | undefined, u: SotpAuditCheck["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "PRICE") return `${sgn}${formatSotpPrice(v, c)}`;
    if (u === "SHARES") return `${sgn}${Math.round(v).toLocaleString("en-US")}`;
    return `${sgn}${formatSotpMoney(v, c)}`;
  };
  const discStr =
    m.conglomerateDiscountPct !== undefined && Number.isFinite(m.conglomerateDiscountPct)
      ? `${m.conglomerateDiscountPct.toFixed(1)}%`
      : "—";

  const lines: string[] = [
    "# Crossfoot Institutional Sum-of-the-Parts (SOTP) Valuation & HoldCo Discount Audit Memo",
    "",
    `- **Company / Deal:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Valuation Date / Case:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **SOTP Audit Score:** **${m.sotpScore}/100 (Grade ${m.sotpGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    `- **Consolidated SOTP EV:** ${m.consolidatedSotpEv !== undefined && Number.isFinite(m.consolidatedSotpEv) ? escMd(formatSotpMoney(m.consolidatedSotpEv, rawCcy)) : "—"} · **Implied Equity (NAV):** ${m.impliedEquityValue !== undefined && Number.isFinite(m.impliedEquityValue) ? escMd(formatSotpMoney(m.impliedEquityValue, rawCcy)) : "—"} · **Implied NAV/Sh:** ${m.impliedNavPerShare !== undefined && Number.isFinite(m.impliedNavPerShare) ? escMd(formatSotpPrice(m.impliedNavPerShare, rawCcy)) : "—"} · **HoldCo Discount:** ${discStr}`,
    "",
    "## Sum-of-the-Parts Verification Checks",
    "| ID | Segment / Bridge | Check | Expected | Actual | Variance | Status | Detail |",
    "| --- | --- | --- | ---: | ---: | ---: | :---: | --- |",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.segmentName)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency || rawCcy, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency || rawCcy, false))} | ${escMd(fmt(c.variance, c.unit, c.currency || rawCcy, true))} | **${c.status}** | ${escMd(c.detail)} |`,
    );
  }
  if (report.segments.length > 0) {
    lines.push(
      "",
      "## SOTP Segment Valuation Breakdown",
      "| Segment | Type | Metric | Multiple | Stake % | Reported EV | Implied EV | % of Gross EV |",
      "| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |",
    );
    for (const s of report.segments) {
      lines.push(
        `| ${escMd(s.name)} | ${s.kind === "CORPORATE_DRAG" ? "Corp Drag" : s.kind === "NON_OPERATING" ? "Non-Op" : "Operating"} | ${s.metricValue !== undefined ? escMd(formatSotpMoney(s.metricValue, s.currency)) : "—"} | ${s.appliedMultipleX !== undefined ? `${s.appliedMultipleX.toFixed(2)}×` : "—"} | ${s.ownershipStakePct.toFixed(1)}% | ${s.reportedEv !== undefined ? escMd(formatSotpMoney(s.reportedEv, s.currency)) : "—"} | ${s.impliedEv !== undefined ? escMd(formatSotpMoney(s.impliedEv, s.currency)) : "—"} | ${s.evShareOfGrossPct !== undefined && Number.isFinite(s.evShareOfGrossPct) ? `${s.evShareOfGrossPct.toFixed(1)}%` : "—"} |`,
      );
    }
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Warnings");
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n");
}
