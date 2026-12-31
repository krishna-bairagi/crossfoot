/**
 * Crossfoot v12.9.0 — 1,420 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #7: Institutional Venture & Growth-Equity Liquidation Preference,
 * Participating Preferred Cap & Exit Proceeds Waterfall Audit Engine
 *
 * Designed for Venture Law (Cooley/Fenwick/WSGR), 409A Valuation, Growth Equity & M&A Deal Teams:
 *  1. WF_WATERFALL_FOOTING          — Sum(Tranche Exit Proceeds) === Total Exit Equity Proceeds (+ Total row reconciliation)
 *  2. WF_OWNERSHIP_FOOTING          — Sum(FD Shares) === Total FD Shares, Sum(Ownership %) === 100.0% & Stated Preference Stack Footing
 *  3. WF_PREFERENCE_CALC            — Per-Tranche Stated Preference === Invested Capital × Liquidation Multiple
 *  4. WF_EXACT_PAYOUT_SIMULATION    — Exact Multi-Tier Seniority & Nash Rational Conversion Equilibrium Solver (Senior-First / Pari-Passu, Non-Participating, Participating Uncapped & Participating Capped [Multiple or Dollar Cap]!)
 *  5. WF_MOIC_AND_PPS_PROOF         — Per-Tranche MOIC === Proceeds ÷ Invested Capital & Exit PPS === Proceeds ÷ Shares
 *  6. WF_OVERHANG_WATCH             — Flags Toxic Terms (Multiple > 1.5×, Uncapped Participating Preferred Double-Dip, or Preference Overhang > 50% / Underwater $0 Exit)
 *  7. WF_EVAL_ERROR                 — Detects Excel Formula Errors (#REF!, #DIV/0!, NaN, Infinity) across ALL table & header cells & STALE_CACHE
 *  + Full Native PDF Table Extraction (`parseWaterfallPdf`) alongside Excel/CSV (`parseWaterfallWorkbook`)!
 */

import { KNOWN_FX_CURRENCIES } from "./fx.ts";
import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type WaterfallCheckKind =
  | "WF_WATERFALL_FOOTING"
  | "WF_OWNERSHIP_FOOTING"
  | "WF_PREFERENCE_CALC"
  | "WF_EXACT_PAYOUT_SIMULATION"
  | "WF_MOIC_AND_PPS_PROOF"
  | "WF_OVERHANG_WATCH"
  | "WF_EVAL_ERROR";

export interface WaterfallAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface WaterfallAuditCheck {
  id: string;
  kind: WaterfallCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sheetName: string;
  trancheName: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "PRICE" | "SHARES";
  currency: string;
  refs: WaterfallAuditRef[];
}

export interface WaterfallTrancheSnapshot {
  sheetName: string;
  currency: string;
  name: string;
  isCommon: boolean;
  seniorityRank: number; // 0/1 = most senior; common = 999
  participating: boolean;
  participationCapX?: number; // e.g. 2.0 or 3.0
  participationCapAmount?: number; // dollar cap when explicitly provided or derived
  liquidationMultipleX: number; // e.g. 1.0, 1.5, 2.0
  investedCapital?: number;
  statedPreference?: number;
  shares?: number;
  ownershipPct?: number;
  reportedProceeds?: number;
  simulatedProceeds?: number;
  reportedMoic?: number;
  impliedMoic?: number;
  reportedPps?: number;
  impliedPps?: number;
}

export interface WaterfallAuditMetrics {
  currency: string;
  trancheCount: number;
  preferredTrancheCount: number;
  totalExitProceeds?: number;
  totalInvestedCapital?: number;
  totalLiquidationPreference?: number;
  preferenceOverhangPct?: number;
  commonProceedsSharePct?: number;
  hasParticipatingPreferred: boolean;
  waterfallScore: number; // 0..100
  waterfallGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface WaterfallExitReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: WaterfallAuditMetrics;
  tranches: WaterfallTrancheSnapshot[];
  checks: WaterfallAuditCheck[];
  warnings: string[];
}

export interface WaterfallAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface WaterfallAuditOptions {
  currency?: string;
  materiality?: number;
  exitProceeds?: number;
}

type WfColRole =
  | "SENIORITY"
  | "LIQ_MULTIPLE"
  | "PARTICIPATION"
  | "PARTICIPATION_CAP"
  | "INVESTED_CAPITAL"
  | "LIQ_PREFERENCE"
  | "SHARES"
  | "OWNERSHIP_PCT"
  | "EXIT_PROCEEDS"
  | "MOIC"
  | "EXIT_PPS";

const WF_MONEY_ROLES = new Set<WfColRole>(["INVESTED_CAPITAL", "LIQ_PREFERENCE", "EXIT_PROCEEDS"]);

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

export function formatWaterfallMoney(val: number, ccy = "USD"): string {
  if (!Number.isFinite(val)) return "—";
  const sym = ccySym(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

export function formatWaterfallPrice(val: number, ccy = "USD"): string {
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

/** RT119-06: Dedicated scale detector for Share Count headers (e.g. "FD Shares (000s)", "Shares (M)", "Shares (K)") — never inherits dollar sheetScale! */
function detectShareHeaderScale(headerText: string): number {
  const s = detectScale(headerText);
  if (s) return s;
  const parenClauses = [...headerText.matchAll(/\(([^)]+)\)/g)].map((m) => (m[1] ?? "").trim());
  for (const cl of parenClauses) {
    if (/^(?:in\s+)?(?:b|bn|billions?)$/i.test(cl)) return 1e9;
    if (/^(?:in\s+)?(?:m|mm|mn|millions?)$/i.test(cl)) return 1e6;
    if (/^(?:in\s+)?(?:k|000s?|thousands?)$/i.test(cl)) return 1e3;
  }
  return 1;
}

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

function classifyWfColHeader(rawHdr: string): WfColRole | null {
  const low = rawHdr.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 90) return null;

  // RT119-16: Check OWNERSHIP_PCT before SHARES so "Shares %" / "% of Shares" maps to OWNERSHIP_PCT!
  if (/\b(?:ownership(?:\s*%|(?:\s+pct))?|fd\s*%|as-?converted\s*%|pro-?rata\s*%|%\s+(?:ownership|of\s+shares|shares)|shares\s*%|equity\s*%)\b/i.test(low)) {
    return "OWNERSHIP_PCT";
  }
  if (/\b(?:seniority|priority|liq(?:uidation)?\s+(?:tier|rank)|pref(?:erence)?\s+(?:tier|rank)|stack\s+order|tier|rank)\b/i.test(low)) return "SENIORITY";
  if (/\b(?:liq(?:uidation)?\s+mult(?:iple)?|pref(?:erence)?\s+mult(?:iple)?|liq\s*x)\b/i.test(low)) return "LIQ_MULTIPLE";
  if (/\b(?:part(?:icipation)?\s+cap|cap\s*\(?[x$€£¥₹₩]\)?|capped\s+at)\b/i.test(low)) return "PARTICIPATION_CAP";
  // RT119-11: Remove bare `\bstructure\b` (false-positives on plain cap tables & debt schedules); require liquidation/participation qualifier!
  if (/\b(?:participat(?:ing|ion)(?:\s+pref(?:erred)?)?|pref(?:erence)?\s+(?:type|structure)|liq(?:uidation)?\s+structure)\b/i.test(low)) return "PARTICIPATION";
  if (/\b(?:invested\s+capital|original\s+investment|cost\s+basis|amount\s+invested|capital\s+invested)\b/i.test(low)) return "INVESTED_CAPITAL";
  if (/\b(?:liq(?:uidation)?\s+pref(?:erence)?(?:\s+amount|\s*\([^)]*\))?|stated\s+pref(?:erence)?|preference\s+stack)\b/i.test(low)) return "LIQ_PREFERENCE";
  if (/\b(?:fully\s+diluted\s+shares|fd\s+shares|as-?converted\s+shares|share\s+count|shares)\b/i.test(low) && !/\bprice|per\s+share|\/sh|%/i.test(low)) return "SHARES";
  if (/\b(?:exit\s+(?:value|proceeds|payout)|total\s+(?:proceeds|payout)|waterfall\s+proceeds|net\s+proceeds|proceeds|payout)\b/i.test(low) && !/\bper\s+share|\/sh|%/i.test(low)) return "EXIT_PROCEEDS";
  // RT119-11: Remove bare `\bmom\b` (Month-over-Month false positive); require MOIC or explicit money-on-money!
  if (/\b(?:moic|m\.?o\.?m\.?\s*mult(?:iple)?|money[\s-]+on[\s-]+money|return\s+multiple|cash-?on-?cash|multiple\s+of\s+invested)\b/i.test(low)) return "MOIC";
  if (/\b(?:exit\s+(?:pps|price\s+per\s+share)|proceeds\s*\/\s*sh(?:are)?|payout\s+per\s+share|implied\s+pps|pps)\b/i.test(low)) return "EXIT_PPS";

  return null;
}

function parseWfNumber(raw: string, role: WfColRole): { value: number; hasInlineMult: boolean; isPct: boolean } | null {
  const s0 = raw.trim();
  if (!s0 || s0 === "-" || s0 === "—" || s0 === "–" || /^n\/?a$|^n\.?m\.?$|^none$|^uncapped$/i.test(s0) || isErrorToken(s0)) return null;
  const isPct = s0.endsWith("%");
  const hasX = /[x×]\s*$/i.test(s0);
  if (WF_MONEY_ROLES.has(role) && (isPct || hasX)) return null;
  let s = s0;
  if (role === "OWNERSHIP_PCT" && isPct) s = s.replace(/%$/, "").trim();
  else if ((role === "LIQ_MULTIPLE" || role === "PARTICIPATION_CAP" || role === "MOIC") && hasX) s = s.replace(/[x×]\s*$/i, "").trim();
  const ccyRe = /^(?:US\$|C\$|A\$|S\$|HK\$|CHF|EUR|GBP|JPY|INR|KRW|CAD|AUD|SGD|USD|[$€£¥₹₩])\s*/i;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) { neg = true; s = s.slice(1, -1).trim(); }
  s = s.replace(ccyRe, "");
  if (s.startsWith("-")) { neg = !neg; s = s.slice(1).trim(); }
  else if (s.startsWith("+")) s = s.slice(1).trim();
  s = s.replace(ccyRe, "");
  let mult = 1;
  let hasInlineMult = false;
  if (WF_MONEY_ROLES.has(role) || role === "SHARES" || role === "PARTICIPATION_CAP") {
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

/** RT119-08: Distinguish multiple caps ("2.0x", header "(x)") from dollar caps ("$40M", header "($M)")! */
interface ParsedCapSpec {
  kind: "MULTIPLE" | "MONEY";
  value: number;
  ref?: WaterfallAuditRef;
}

function parseParticipationCapValue(
  rawText: string,
  numVal: number | undefined,
  headerText: string,
  headerScale: number,
  inlineSuffixScaled: boolean,
  ref?: WaterfallAuditRef,
): ParsedCapSpec | undefined {
  const s = rawText.trim();
  if (!s && numVal === undefined) return undefined;
  if (s && (/^[-—–]+$|^n\/?a$|^none$|^uncapped$/i.test(s) || isErrorToken(s))) return undefined;
  const hdrIsMoney = /[$€£¥₹₩]|\b(?:usd|eur|gbp|cad|aud|millions?|mm|mn|thousands?|000s?|billions?|bn|amount|\$)\b/i.test(headerText);
  const valHasCcyOrUnit = /(?:US\$|C\$|A\$|S\$|HK\$|[$€£¥₹₩])|[0-9]\s*(?:bn|b|mm|mn|m|k)\b/i.test(s);
  const valHasX = /[x×]\s*$/i.test(s);

  if (numVal !== undefined) {
    if (hdrIsMoney && !valHasX) {
      return { kind: "MONEY", value: inlineSuffixScaled ? numVal : numVal * headerScale, ref };
    }
    return { kind: "MULTIPLE", value: numVal, ref };
  }
  const pt = parseWfNumber(s, "PARTICIPATION_CAP");
  if (!pt) return undefined;
  if (!valHasX && (valHasCcyOrUnit || hdrIsMoney)) {
    return { kind: "MONEY", value: pt.hasInlineMult ? pt.value : pt.value * headerScale, ref };
  }
  return { kind: "MULTIPLE", value: pt.value, ref };
}

/** RT119-04: Handle "Non participating", "Not Participating", "Unparticipating", "Part.", "Double-Dip", "Uncapped" accurately! */
function parseParticipationText(raw: string, moneyScale = 1): { participating: boolean; cap?: ParsedCapSpec } {
  const low = raw.trim().toLowerCase();
  if (!low || /\b(?:non[\s-]*participat\w*|not\s+participat\w*|unparticipat\w*|no|false|0|common|n\/a)\b|^[-—–]+$/i.test(low)) {
    return { participating: false };
  }
  if (/\b(?:participat\w*|full\s+part\.?|part\.|yes|true|1|capped|double[\s-]*dip|uncapped)\b/i.test(low)) {
    const capXM = low.match(/(\d+(?:\.\d+)?)\s*[x×]/i);
    if (capXM) return { participating: true, cap: { kind: "MULTIPLE", value: Number(capXM[1]) } };
    const capMoneyM = low.match(/(?:[$€£¥₹₩]\s*)(\d+(?:,\d{3})*(?:\.\d+)?)\s*(bn|b|mm|mn|m|k)?\b/i);
    if (capMoneyM) {
      const base = Number(capMoneyM[1]!.replace(/,/g, ""));
      const u = (capMoneyM[2] ?? "").toLowerCase();
      const mult = u === "b" || u === "bn" ? 1e9 : u === "m" || u === "mm" || u === "mn" ? 1e6 : u === "k" ? 1e3 : moneyScale;
      if (Number.isFinite(base)) return { participating: true, cap: { kind: "MONEY", value: base * mult } };
    }
    return { participating: true };
  }
  return { participating: false };
}

/** RT119-09: Parse textual seniority ranks ("Senior", "Junior", "1st", "Tier 2", "Pari Passu", "Mezzanine", "Subordinated") + preserve 0! */
function parseSeniorityText(raw: string, numVal: number | undefined): { rank?: number; isJunior?: boolean; isPariPassu?: boolean } {
  if (numVal !== undefined && Number.isFinite(numVal)) {
    return { rank: Math.max(0, Math.round(numVal)) };
  }
  const low = raw.trim().toLowerCase();
  if (!low || /^[-—–]+$|^n\/?a$/i.test(low)) return {};
  if (/\bpari[\s-]*passu\b|\bequal\b/i.test(low)) return { isPariPassu: true };
  const numM = low.match(/(?:tier|rank|priority|class|tranche)?\s*(\d+)(?:st|nd|rd|th)?\b/i);
  if (numM) return { rank: Math.max(0, Number(numM[1])) };
  if (/\b(?:most\s+senior|first|primary|senior)\b/i.test(low) && !/\bsubordinat|junior\b/i.test(low)) return { rank: 1 };
  if (/\b(?:second|mezzanine|mezz)\b/i.test(low)) return { rank: 2 };
  if (/\b(?:third)\b/i.test(low)) return { rank: 3 };
  if (/\b(?:junior|subordinat\w*|last)\b/i.test(low)) return { isJunior: true };
  return {};
}

/** RT119-16: Never misclassify "Founders Preferred" or "Series A - Founder" as Common; identify Warrants separately! */
function isCommonTrancheName(name: string): boolean {
  if (/\b(?:preferred|pref\.?|series\s+[a-z0-9])\b/i.test(name)) return false;
  return /\b(?:common(?:\s+stock)?|founders?|employee\s+options?|option\s+pool|esop|rsu|ordinary\s+shares)\b/i.test(name);
}

function isWarrantTrancheName(name: string): boolean {
  return /\bwarrants?\b/i.test(name);
}

function isDebtScheduleRowName(name: string): boolean {
  return /\b(?:term\s+loan|revolver|revolving\s+credit|credit\s+facility|senior\s+notes?|subordinated\s+(?:notes?|debt)|first\s+lien|second\s+lien|high\s+yield\s+bond|debenture)\b/i.test(name);
}

/** RT119-10: Separate subtotals ("Total Preferred", "Subtotal Preferred") from Grand Totals so Common Stock is never dropped! */
function isSubtotalRowName(name: string): boolean {
  const low = name.trim().toLowerCase();
  if (/^sub[\s-]*total\b/i.test(low)) return true;
  if (/^total\s+(?:preferred(?:\s+stock)?|common(?:\s+stock)?|series\b|options?|option\s+pool|warrants?|equity\s+awards?|convertible\s+notes?)\b/i.test(low)) {
    return true;
  }
  return false;
}

function isGrandTotalRowName(name: string): boolean {
  const low = name.trim().toLowerCase();
  if (isSubtotalRowName(low)) return false;
  return /^(?:grand\s+total|total(?:\s+(?:waterfall|equity|exit(?:\s+proceeds|\s+value)?|proceeds|payout|all\s+classes|fully\s+diluted|fd(?:\s+shares)?|capitalization|cap\s+table))?)\s*:?$/i.test(low);
}

interface RawTrancheRow {
  sheetName: string;
  name: string;
  isCommon: boolean;
  isWarrant: boolean;
  seniorityRank: number;
  participating: boolean;
  participationCap?: ParsedCapSpec;
  liqMultipleX: number;
  hasExplicitLiqMult: boolean;
  investedCapital?: { value: number; ref: WaterfallAuditRef };
  statedPreference?: { value: number; ref: WaterfallAuditRef };
  shares?: { value: number; ref: WaterfallAuditRef };
  ownershipPct?: { value: number; rawNum: number; ref: WaterfallAuditRef; explicitPct: boolean };
  reportedProceeds?: { value: number; ref: WaterfallAuditRef };
  reportedMoic?: { value: number; ref: WaterfallAuditRef };
  reportedPps?: { value: number; ref: WaterfallAuditRef };
  partRef?: WaterfallAuditRef;
  multRef?: WaterfallAuditRef;
}

interface ParsedWaterfallData {
  sheetName: string;
  currency: string;
  moneyScale: number;
  headerExitProceeds?: { value: number; ref: WaterfallAuditRef };
  rowTotalExitProceeds?: { value: number; ref: WaterfallAuditRef };
  totalShares?: { value: number; ref: WaterfallAuditRef };
  totalOwnershipPct?: { value: number; rawNum: number; explicitPct: boolean; ref: WaterfallAuditRef };
  totalPreference?: { value: number; ref: WaterfallAuditRef };
  tranches: RawTrancheRow[];
  formulaErrors: Array<{ tranche: string; colLabel: string; raw: string; ref: WaterfallAuditRef }>;
  warnings: string[];
}

/** RT119-07: Normalize OWNERSHIP_PCT at the column level so `[30, 0.5, 69.5]` stays `[30%, 0.5%, 69.5%]` instead of turning `0.5` into `50%`! */
function normalizeOwnershipColumn(
  tranches: RawTrancheRow[],
  totalOwnershipPct?: { value: number; rawNum: number; explicitPct: boolean; ref: WaterfallAuditRef },
): void {
  const unformatted = tranches.filter((t) => t.ownershipPct && !t.ownershipPct.explicitPct);
  if (unformatted.length === 0) return;
  const rawSum = tranches.reduce((a, t) => {
    if (!t.ownershipPct) return a;
    return a + (t.ownershipPct.explicitPct ? t.ownershipPct.value / 100 : t.ownershipPct.rawNum);
  }, 0);
  const allUnformattedLeq1 = unformatted.every((t) => Math.abs(t.ownershipPct!.rawNum) <= 1.05);
  const treatAsDecimalFraction = allUnformattedLeq1 && rawSum > 0 && rawSum <= 1.25;
  for (const t of unformatted) {
    t.ownershipPct!.value = treatAsDecimalFraction ? t.ownershipPct!.rawNum * 100 : t.ownershipPct!.rawNum;
  }
  if (totalOwnershipPct && !totalOwnershipPct.explicitPct) {
    totalOwnershipPct.value = treatAsDecimalFraction ? totalOwnershipPct.rawNum * 100 : totalOwnershipPct.rawNum;
  }
}

/** RT119-09: Resolve deferred "Junior" / "Pari Passu" seniority ranks once all preferred rows are collected! */
function resolveDeferredSeniority(
  rows: Array<{ row: RawTrancheRow; senInfo: { rank?: number; isJunior?: boolean; isPariPassu?: boolean } }>,
): void {
  let maxExplicitRank = 0;
  for (const item of rows) {
    if (!item.row.isCommon && item.senInfo.rank !== undefined && item.senInfo.rank > maxExplicitRank) {
      maxExplicitRank = item.senInfo.rank;
    }
  }
  let lastPrefRank = 1;
  for (const item of rows) {
    if (item.row.isCommon) {
      item.row.seniorityRank = 999;
      continue;
    }
    if (item.senInfo.rank !== undefined) {
      item.row.seniorityRank = item.senInfo.rank;
      lastPrefRank = item.senInfo.rank;
    } else if (item.senInfo.isPariPassu) {
      item.row.seniorityRank = lastPrefRank;
    } else if (item.senInfo.isJunior) {
      item.row.seniorityRank = Math.max(2, maxExplicitRank + 1);
      lastPrefRank = item.row.seniorityRank;
    } else {
      item.row.seniorityRank = 1;
      lastPrefRank = 1;
    }
  }
}

const SCOPE_CAVEAT_RE = /\b(?:accrued\s+dividends?|cumulative\s+dividends?|pik\s+dividends?|strike\s+price|exercise\s+price|management\s+carve[\s-]*out|transaction\s+fees?|deal\s+expenses?|escrow|holdback|unallocated\s+(?:option\s+)?pool)\b/i;

function parseWaterfallWorkbook(
  wb: XlsxWorkbookModel,
  overrideCcy?: string,
  targetExitProceeds?: number,
): ParsedWaterfallData | null {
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

  const candidates: Array<{ data: ParsedWaterfallData; score: number }> = [];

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
        errRaw: isNonFinite ? "#NUM!" : (raw || "#ERR!"),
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
    const sheetScale = detectScale(banner) ?? 1;
    const sheetCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();

    const formulaErrors: Array<{ tranche: string; colLabel: string; raw: string; ref: WaterfallAuditRef }> = [];
    const warnings: string[] = [];
    const seenScopeCaveats = new Set<string>();

    // RT119-13 + RT119-24: Look for standalone "Exit Value / Total Exit Proceeds" key-value row above table (cols c+1..c+2, label scale, capture errors & STALE_CACHE!)
    let headerExitProceeds: { value: number; ref: WaterfallAuditRef } | undefined;
    for (let r = 1; r <= Math.min(maxRow, 10); r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      for (let c = 1; c <= Math.min(maxCol, 6); c++) {
        const lc = rm.get(c);
        if (!lc || lc.num !== undefined) continue;
        if (/^\s*(?:total\s+)?(?:exit\s+(?:value|equity\s+value|proceeds|valuation)|distributable\s+proceeds|purchase\s+price)(?:\s*\([^)]*\))?\s*:?\s*$/i.test(lc.raw)) {
          const lblScale = detectScale(lc.raw) ?? sheetScale;
          for (let offset = 1; offset <= 2; offset++) {
            const vc = rm.get(c + offset);
            if (!vc) continue;
            if (vc.err) {
              formulaErrors.push({
                tranche: "Total Waterfall",
                colLabel: lc.raw.trim(),
                raw: vc.errRaw || vc.raw || "#ERR!",
                ref: { sheet: sheet.name, address: vc.addr, label: lc.raw.trim() },
              });
              break;
            }
            if (vc.staleCache) {
              warnings.push(`Stale cached formula value at ${sheet.name}!${vc.addr} (${lc.raw.trim()}); audited recomputed value.`);
            }
            let v: number | undefined;
            if (vc.num !== undefined) v = vc.inlineSuffixScaled ? vc.num : vc.num * lblScale;
            else {
              const pt = parseWfNumber(vc.raw, "EXIT_PROCEEDS");
              if (pt) v = pt.hasInlineMult ? pt.value : pt.value * lblScale;
            }
            if (v !== undefined && Number.isFinite(v) && v >= 0) {
              headerExitProceeds = { value: v, ref: { sheet: sheet.name, address: vc.addr, label: lc.raw.trim() } };
              break;
            }
          }
        }
      }
    }

    // Find waterfall header row
    let hdrRow = -1;
    let roleByCol = new Map<number, { role: WfColRole; headerText: string; scale: number }>();
    let allExitCols: Array<{ col: number; headerText: string; scale: number }> = [];
    let nameCol: number | undefined;
    let firstRoleCol = Infinity;

    for (let r = 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      const candRoles = new Map<number, { role: WfColRole; headerText: string; scale: number }>();
      const candExitCols: Array<{ col: number; headerText: string; scale: number }> = [];
      let candFirst = Infinity;
      let candName: number | undefined;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rm.get(c);
        if (!cell || !cell.raw.trim() || cell.num !== undefined) continue;
        const role = classifyWfColHeader(cell.raw);
        if (role === "EXIT_PROCEEDS") {
          const sc = detectScale(cell.raw) ?? sheetScale;
          candExitCols.push({ col: c, headerText: cell.raw.trim(), scale: sc });
          if (![...candRoles.values()].some((v) => v.role === "EXIT_PROCEEDS")) {
            candRoles.set(c, { role, headerText: cell.raw.trim(), scale: sc });
            if (c < candFirst) candFirst = c;
          }
        } else if (role && ![...candRoles.values()].some((v) => v.role === role)) {
          const sc = role === "SHARES" ? detectShareHeaderScale(cell.raw) : (detectScale(cell.raw) ?? sheetScale);
          candRoles.set(c, { role, headerText: cell.raw.trim(), scale: sc });
          if (c < candFirst) candFirst = c;
        } else if (candName === undefined && /^\s*(?:class|series|tranche|share\s+class|security|stakeholder|holder|investor)\b/i.test(cell.raw)) {
          // RT119-24: Pick leftmost matching name column!
          candName = c;
        }
      }
      const rSet = new Set([...candRoles.values()].map((v) => v.role));
      // RT119-11: Require genuine liquidation-waterfall signal (LIQ_PREFERENCE, LIQ_MULTIPLE, or explicit PARTICIPATION)
      const hasWfSig =
        (rSet.has("LIQ_PREFERENCE") || rSet.has("LIQ_MULTIPLE") || rSet.has("PARTICIPATION")) &&
        (rSet.has("EXIT_PROCEEDS") || rSet.has("OWNERSHIP_PCT") || rSet.has("SHARES"));
      if (hasWfSig && candRoles.size >= 3) {
        hdrRow = r;
        roleByCol = candRoles;
        allExitCols = candExitCols;
        nameCol = candName;
        firstRoleCol = candFirst;
        break;
      }
    }

    if (hdrRow === -1) continue;

    // RT119-21: Detect domain scope caveat headers (Accrued Dividends, Strike Price, Carve-Out, Escrow, Transaction Fees)
    const hdrRowMap = grid.get(hdrRow);
    if (hdrRowMap) {
      for (const hc of hdrRowMap.values()) {
        const m = hc.raw.match(SCOPE_CAVEAT_RE);
        if (m) seenScopeCaveats.add(m[0]);
      }
    }

    // RT119-19: If multiple EXIT_PROCEEDS scenario columns exist (e.g. "$50M Exit", "$100M Exit", "$250M Exit"), pick the one matching target/header exit proceeds!
    if (allExitCols.length > 1) {
      const desiredExit = targetExitProceeds ?? headerExitProceeds?.value;
      let chosen = allExitCols[0]!;
      if (desiredExit !== undefined && desiredExit > 0) {
        for (const ec of allExitCols) {
          const hm = ec.headerText.match(/(?:[$€£¥₹₩]\s*)(\d+(?:,\d{3})*(?:\.\d+)?)\s*(bn|b|mm|mn|m|k)?\b/i);
          if (hm) {
            const base = Number(hm[1]!.replace(/,/g, ""));
            const u = (hm[2] ?? "").toLowerCase();
            const mult = u === "b" || u === "bn" ? 1e9 : u === "m" || u === "mm" || u === "mn" ? 1e6 : u === "k" ? 1e3 : sheetScale;
            if (Math.abs(base * mult - desiredExit) <= Math.max(1000, desiredExit * 0.01)) {
              chosen = ec;
              break;
            }
          }
        }
      }
      for (const [colIdx, info] of [...roleByCol.entries()]) {
        if (info.role === "EXIT_PROCEEDS") roleByCol.delete(colIdx);
      }
      roleByCol.set(chosen.col, { role: "EXIT_PROCEEDS", headerText: chosen.headerText, scale: chosen.scale });
      const skipped = allExitCols.filter((ec) => ec.col !== chosen.col).map((ec) => `"${ec.headerText}"`).join(", ");
      warnings.push(`Multiple exit-proceeds scenario columns detected on "${sheet.name}"; audited "${chosen.headerText}" (skipped: ${skipped}).`);
    }

    const rawRowsWithSen: Array<{ row: RawTrancheRow; senInfo: { rank?: number; isJunior?: boolean; isPariPassu?: boolean } }> = [];
    let rowTotalExitProceeds: { value: number; ref: WaterfallAuditRef } | undefined;
    let totalShares: { value: number; ref: WaterfallAuditRef } | undefined;
    let totalOwnershipPct: { value: number; rawNum: number; explicitPct: boolean; ref: WaterfallAuditRef } | undefined;
    let totalPreference: { value: number; ref: WaterfallAuditRef } | undefined;
    let sawGrandTotal = false;

    for (let r = hdrRow + 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm || rm.size === 0) {
        if (rawRowsWithSen.length > 0 && sawGrandTotal) break;
        continue;
      }

      // RT119-13: Check nameCol error cells too!
      let trancheName = "";
      if (nameCol !== undefined) {
        const nc = rm.get(nameCol);
        if (nc?.err) {
          formulaErrors.push({
            tranche: `Row ${r}`,
            colLabel: "Share Class",
            raw: nc.errRaw || nc.raw || "#ERR!",
            ref: { sheet: sheet.name, address: nc.addr, label: `Row ${r} — Share Class` },
          });
          trancheName = `Row ${r}`;
        } else if (nc?.raw.trim() && nc.num === undefined && !isErrorToken(nc.raw)) {
          trancheName = nc.raw.trim();
        }
      }
      if (!trancheName) {
        for (let lc = 1; lc < firstRoleCol; lc++) {
          const c = rm.get(lc);
          if (c?.raw.trim() && c.num === undefined && !isErrorToken(c.raw)) {
            trancheName = c.raw.trim();
            break;
          }
        }
      }
      if (!trancheName) continue;

      const caveatMatch = trancheName.match(SCOPE_CAVEAT_RE);
      if (caveatMatch) seenScopeCaveats.add(caveatMatch[0]);

      // RT119-13: Scan ALL columns 1..maxCol inside table bounds for formula errors & STALE_CACHE (including non-role columns like Accrued Div)!
      let hasAnyVal = false;
      for (let colIdx = 1; colIdx <= maxCol; colIdx++) {
        const vc = rm.get(colIdx);
        if (!vc) continue;
        const info = roleByCol.get(colIdx);
        const colHdr = info?.headerText ?? hdrRowMap?.get(colIdx)?.raw.trim() ?? `Col ${colIdx}`;
        if (vc.err && colIdx !== nameCol) {
          hasAnyVal = true;
          formulaErrors.push({
            tranche: trancheName,
            colLabel: colHdr,
            raw: vc.errRaw || vc.raw || "#ERR!",
            ref: { sheet: sheet.name, address: vc.addr, label: `${trancheName} — ${colHdr}` },
          });
        } else if (vc.staleCache) {
          warnings.push(`Stale cached formula value at ${sheet.name}!${vc.addr} (${trancheName} — ${colHdr}); audited recomputed value.`);
        }
        if (info && (vc.num !== undefined || (vc.raw.trim() && !/^[-—–]+$/.test(vc.raw.trim())))) hasAnyVal = true;
      }
      if (!hasAnyVal) continue;

      const extractNum = (role: WfColRole): { value: number; rawNum: number; ref: WaterfallAuditRef; explicitPct: boolean } | undefined => {
        for (const [colIdx, info] of roleByCol.entries()) {
          if (info.role !== role) continue;
          const vc = rm.get(colIdx);
          if (!vc || vc.err) return undefined;
          const ref: WaterfallAuditRef = { sheet: sheet.name, address: vc.addr, label: `${trancheName} — ${info.headerText}` };
          const isMoney = WF_MONEY_ROLES.has(role);
          // RT119-06: Apply header scale for both MONEY roles AND SHARES role (where info.scale is detectShareHeaderScale!)
          const colScale = isMoney || role === "SHARES" ? info.scale : 1;
          if (vc.num !== undefined) {
            if (role === "OWNERSHIP_PCT") {
              const v = vc.isPctFmt ? vc.num * 100 : vc.num;
              return { value: v, rawNum: vc.num, ref, explicitPct: vc.isPctFmt };
            }
            const scaled = vc.inlineSuffixScaled ? vc.num : vc.num * colScale;
            return { value: scaled, rawNum: vc.num, ref, explicitPct: false };
          }
          const pt = parseWfNumber(vc.raw, role);
          if (pt) {
            if (role === "OWNERSHIP_PCT") {
              return { value: pt.value, rawNum: pt.value, ref, explicitPct: pt.isPct };
            }
            const scaled = pt.hasInlineMult ? pt.value : pt.value * colScale;
            return { value: scaled, rawNum: pt.value, ref, explicitPct: false };
          }
        }
        return undefined;
      };

      const extractRawCell = (role: WfColRole): { snap: CellSnap; info: { role: WfColRole; headerText: string; scale: number }; ref: WaterfallAuditRef } | undefined => {
        for (const [colIdx, info] of roleByCol.entries()) {
          if (info.role !== role) continue;
          const vc = rm.get(colIdx);
          if (!vc || vc.err) return undefined;
          return { snap: vc, info, ref: { sheet: sheet.name, address: vc.addr, label: `${trancheName} — ${info.headerText}` } };
        }
        return undefined;
      };

      // RT119-10: Skip subtotal rows ("Total Preferred", "Subtotal Preferred") cleanly without ending table or overwriting grand totals!
      if (isSubtotalRowName(trancheName)) continue;

      if (isGrandTotalRowName(trancheName)) {
        sawGrandTotal = true;
        const tp = extractNum("EXIT_PROCEEDS");
        if (tp) rowTotalExitProceeds = { value: tp.value, ref: tp.ref };
        const ts = extractNum("SHARES");
        if (ts) totalShares = { value: ts.value, ref: ts.ref };
        const to = extractNum("OWNERSHIP_PCT");
        if (to) totalOwnershipPct = { value: to.value, rawNum: to.rawNum, explicitPct: to.explicitPct, ref: to.ref };
        const tpref = extractNum("LIQ_PREFERENCE");
        if (tpref) totalPreference = { value: tpref.value, ref: tpref.ref };
        continue;
      }

      // RT119-11: Skip debt schedule rows
      if (isDebtScheduleRowName(trancheName)) continue;

      const isCommon = isCommonTrancheName(trancheName);
      const isWarrant = !isCommon && isWarrantTrancheName(trancheName);
      const senCell = extractRawCell("SENIORITY");
      const senInfo = senCell ? parseSeniorityText(senCell.snap.raw, senCell.snap.num) : {};

      const multEntry = extractNum("LIQ_MULTIPLE");
      const hasExplicitLiqMult = multEntry !== undefined;
      const liqMultipleX = isCommon ? 0 : multEntry !== undefined ? multEntry.value : isWarrant ? 0 : 1.0;

      const partCell = extractRawCell("PARTICIPATION");
      const parsedPart = partCell?.snap.raw.trim() ? parseParticipationText(partCell.snap.raw, sheetScale) : { participating: false };
      const capCell = extractRawCell("PARTICIPATION_CAP");
      const parsedCapFromCol = capCell
        ? parseParticipationCapValue(
            capCell.snap.raw,
            capCell.snap.num,
            capCell.info.headerText,
            capCell.info.scale,
            capCell.snap.inlineSuffixScaled,
            capCell.ref,
          )
        : undefined;
      const participating = isCommon || isWarrant ? false : parsedPart.participating;
      const participationCap = participating ? (parsedCapFromCol ?? parsedPart.cap) : undefined;

      rawRowsWithSen.push({
        senInfo,
        row: {
          sheetName: sheet.name,
          name: trancheName,
          isCommon,
          isWarrant,
          seniorityRank: isCommon ? 999 : 1,
          participating,
          participationCap,
          liqMultipleX,
          hasExplicitLiqMult,
          investedCapital: extractNum("INVESTED_CAPITAL"),
          statedPreference: extractNum("LIQ_PREFERENCE"),
          shares: extractNum("SHARES"),
          ownershipPct: extractNum("OWNERSHIP_PCT"),
          reportedProceeds: extractNum("EXIT_PROCEEDS"),
          reportedMoic: extractNum("MOIC"),
          reportedPps: extractNum("EXIT_PPS"),
          partRef: partCell?.ref,
          multRef: multEntry?.ref,
        },
      });
    }

    if (rawRowsWithSen.length === 0) continue;

    resolveDeferredSeniority(rawRowsWithSen);
    const tranches = rawRowsWithSen.map((x) => x.row);
    normalizeOwnershipColumn(tranches, totalOwnershipPct);

    if (seenScopeCaveats.size > 0) {
      warnings.push(
        `Detected additional waterfall terms (${[...seenScopeCaveats].join(", ")}) on "${sheet.name}"; exact payout simulation models base seniority, stated preferences, rational conversion, and participation caps.`,
      );
    }

    const score =
      tranches.length * 4 +
      (headerExitProceeds || rowTotalExitProceeds ? 5 : 0) +
      (/\bwaterfall\b|\bliquidation\b|\bexit\b/i.test(sheet.name) ? 4 : 0);
    candidates.push({
      score,
      data: {
        sheetName: sheet.name,
        currency: sheetCcy,
        moneyScale: sheetScale,
        headerExitProceeds,
        rowTotalExitProceeds,
        totalShares,
        totalOwnershipPct,
        totalPreference,
        tranches,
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
    best.warnings.push(`Multiple waterfall candidate sheets detected; audited "${best.sheetName}" (other sheets: ${others}).`);
  }
  return best;
}

/** RT119-03 + RT119-20: Native PDF Table Extractor with table scoring, SHARES support, banner Exit Proceeds, participation & cap parsing! */
function parseWaterfallPdf(pdfDoc: PdfExtractionResult, overrideCcy?: string): ParsedWaterfallData | null {
  if (!pdfDoc.tables || pdfDoc.tables.length === 0) return null;
  const candidates: Array<{ data: ParsedWaterfallData; score: number }> = [];

  for (const ptbl of pdfDoc.tables) {
    const banner = `${ptbl.title ?? ""} ${ptbl.bannerText ?? ""}`;
    const rawScale = Number(ptbl.bannerScale ?? 1n);
    const tblScale = rawScale > 1 ? rawScale : (detectScale(banner) ?? 1);
    const tblCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();
    const roleByCol = new Map<number, { role: WfColRole; headerText: string; scale: number }>();
    ptbl.headers.forEach((h, idx) => {
      const role = classifyWfColHeader(h);
      if (role && ![...roleByCol.values()].some((v) => v.role === role)) {
        const sc = role === "SHARES" ? detectShareHeaderScale(h) : (detectScale(h) ?? tblScale);
        roleByCol.set(idx, { role, headerText: h.trim(), scale: sc });
      }
    });
    const rSet = new Set([...roleByCol.values()].map((v) => v.role));
    const hasWfSig =
      (rSet.has("LIQ_PREFERENCE") || rSet.has("LIQ_MULTIPLE") || rSet.has("PARTICIPATION")) &&
      (rSet.has("EXIT_PROCEEDS") || rSet.has("OWNERSHIP_PCT") || rSet.has("SHARES"));
    if (!hasWfSig || roleByCol.size < 3) continue;

    const warnings: string[] = [];
    const formulaErrors: Array<{ tranche: string; colLabel: string; raw: string; ref: WaterfallAuditRef }> = [];

    // Extract standalone Total Exit Proceeds from PDF banner text if present
    let headerExitProceeds: { value: number; ref: WaterfallAuditRef } | undefined;
    const bannerExitM = banner.match(/(?:total\s+)?(?:exit\s+(?:value|equity\s+value|proceeds|valuation)|purchase\s+price)\s*[:=]?\s*(?:US\$|C\$|A\$|S\$|HK\$|[$€£¥₹₩])?\s*(\d+(?:,\d{3})*(?:\.\d+)?)\s*(bn|b|mm|mn|m|k)?\b/i);
    if (bannerExitM) {
      const base = Number(bannerExitM[1]!.replace(/,/g, ""));
      const u = (bannerExitM[2] ?? "").toLowerCase();
      const mult = u === "b" || u === "bn" ? 1e9 : u === "m" || u === "mm" || u === "mn" ? 1e6 : u === "k" ? 1e3 : tblScale;
      if (Number.isFinite(base) && base >= 0) {
        headerExitProceeds = {
          value: base * mult,
          ref: { sheet: `PDF p.${ptbl.page}`, address: "Banner", label: "Total Exit Proceeds" },
        };
      }
    }

    const rawRowsWithSen: Array<{ row: RawTrancheRow; senInfo: { rank?: number; isJunior?: boolean; isPariPassu?: boolean } }> = [];
    let rowTotalExitProceeds: { value: number; ref: WaterfallAuditRef } | undefined;
    let totalShares: { value: number; ref: WaterfallAuditRef } | undefined;
    let totalOwnershipPct: { value: number; rawNum: number; explicitPct: boolean; ref: WaterfallAuditRef } | undefined;
    let totalPreference: { value: number; ref: WaterfallAuditRef } | undefined;
    let sawParticipationCell = false;

    for (const row of ptbl.rows) {
      const name = (row.label ?? "").trim();
      if (!name) continue;
      if (isErrorToken(name)) {
        formulaErrors.push({
          tranche: `Row ${row.rowIndex + 1}`,
          colLabel: "Share Class",
          raw: name,
          ref: { sheet: `PDF p.${ptbl.page}`, address: `R${row.rowIndex + 1}C1`, label: `Row ${row.rowIndex + 1}` },
        });
        continue;
      }

      const getCell = (role: WfColRole) => {
        for (const c of row.cells) {
          const info = roleByCol.get(c.colIndex);
          if (!info || info.role !== role) continue;
          const ref: WaterfallAuditRef = { sheet: `PDF p.${c.page}`, address: `R${c.rowIndex + 1}C${c.colIndex + 1}`, label: `${name} — ${info.headerText}` };
          return { c, info, ref };
        }
        return undefined;
      };

      const getVal = (role: WfColRole) => {
        const hit = getCell(role);
        if (!hit) return undefined;
        const { c, info, ref } = hit;
        if (isErrorToken(c.rawText)) {
          formulaErrors.push({ tranche: name, colLabel: info.headerText, raw: c.rawText.trim(), ref });
          return undefined;
        }
        // Reject % or x tokens in money roles
        if (WF_MONEY_ROLES.has(role) && (c.parsed.isPercent || /[x×]\s*$/i.test(c.rawText.trim()))) return undefined;
        let val = WF_MONEY_ROLES.has(role) ? Number(c.parsed.valueMicro) / 1e6 : Number(c.parsed.displayedValueMicro) / 1e6;
        if (WF_MONEY_ROLES.has(role) && c.appliedScale === 1n && info.scale > 1 && c.scaleSource === "none") val *= info.scale;
        if (role === "SHARES" && c.appliedScale === 1n && info.scale > 1 && c.scaleSource === "none") val *= info.scale;
        if (Number.isFinite(val)) return { value: val, rawNum: val, ref, explicitPct: c.parsed.isPercent };
        return undefined;
      };

      if (isSubtotalRowName(name)) continue;
      if (isGrandTotalRowName(name)) {
        const tp = getVal("EXIT_PROCEEDS");
        if (tp) rowTotalExitProceeds = { value: tp.value, ref: tp.ref };
        const ts = getVal("SHARES");
        if (ts) totalShares = { value: ts.value, ref: ts.ref };
        const to = getVal("OWNERSHIP_PCT");
        if (to) totalOwnershipPct = { value: to.value, rawNum: to.rawNum, explicitPct: to.explicitPct, ref: to.ref };
        const tpref = getVal("LIQ_PREFERENCE");
        if (tpref) totalPreference = { value: tpref.value, ref: tpref.ref };
        continue;
      }
      if (isDebtScheduleRowName(name)) continue;

      const isCommon = isCommonTrancheName(name);
      const isWarrant = !isCommon && isWarrantTrancheName(name);
      const senHit = getCell("SENIORITY");
      const senVal = getVal("SENIORITY");
      const senInfo = senHit ? parseSeniorityText(senHit.c.rawText, senVal?.value) : {};

      const multEntry = getVal("LIQ_MULTIPLE");
      const partHit = getCell("PARTICIPATION");
      if (partHit) sawParticipationCell = true;
      const partFromCell = partHit ? parseParticipationText(partHit.c.rawText, tblScale) : undefined;
      const partFromLabel = parseParticipationText(name, tblScale);
      const parsedPart = partFromCell ?? partFromLabel;

      const capHit = getCell("PARTICIPATION_CAP");
      const capNum = getVal("PARTICIPATION_CAP");
      const parsedCapFromCol = capHit
        ? parseParticipationCapValue(capHit.c.rawText, capNum?.value, capHit.info.headerText, capHit.info.scale, capHit.c.scaleSource === "suffix", capHit.ref)
        : undefined;

      const participating = isCommon || isWarrant ? false : parsedPart.participating;
      const participationCap = participating ? (parsedCapFromCol ?? parsedPart.cap) : undefined;

      rawRowsWithSen.push({
        senInfo,
        row: {
          sheetName: ptbl.title || `PDF p.${ptbl.page}`,
          name,
          isCommon,
          isWarrant,
          seniorityRank: isCommon ? 999 : 1,
          participating,
          participationCap,
          liqMultipleX: isCommon ? 0 : multEntry !== undefined ? multEntry.value : isWarrant ? 0 : 1.0,
          hasExplicitLiqMult: multEntry !== undefined,
          investedCapital: getVal("INVESTED_CAPITAL"),
          statedPreference: getVal("LIQ_PREFERENCE"),
          shares: getVal("SHARES"),
          ownershipPct: getVal("OWNERSHIP_PCT"),
          reportedProceeds: getVal("EXIT_PROCEEDS"),
          reportedMoic: getVal("MOIC"),
          reportedPps: getVal("EXIT_PPS"),
          partRef: partHit?.ref,
          multRef: multEntry?.ref,
        },
      });
    }

    if (rawRowsWithSen.length === 0) continue;
    resolveDeferredSeniority(rawRowsWithSen);
    const tranches = rawRowsWithSen.map((x) => x.row);
    normalizeOwnershipColumn(tranches, totalOwnershipPct);

    if (rSet.has("PARTICIPATION") && !sawParticipationCell && !tranches.some((t) => t.participating)) {
      warnings.push(
        `PDF table "${ptbl.title || `PDF p.${ptbl.page}`}" contains a Participating column whose non-numeric text cells were not present in numeric PDF extraction; verify participation terms in source Excel/CSV if any class is Participating.`,
      );
    }

    const score =
      tranches.length * 4 +
      (headerExitProceeds || rowTotalExitProceeds ? 5 : 0) +
      (/\bwaterfall\b|\bliquidation\b|\bexit\b/i.test(banner) ? 4 : 0);
    candidates.push({
      score,
      data: {
        sheetName: ptbl.title || `PDF p.${ptbl.page}`,
        currency: tblCcy,
        moneyScale: tblScale,
        headerExitProceeds,
        rowTotalExitProceeds,
        totalShares,
        totalOwnershipPct,
        totalPreference,
        tranches,
        formulaErrors,
        warnings,
      },
    });
  }

  if (candidates.length === 0) return null;
  candidates.sort((a, b) => b.score - a.score);
  return candidates[0]!.data;
}

interface SimTranche {
  idx: number;
  isCommon: boolean;
  seniorityRank: number;
  participating: boolean;
  participationCap?: number;
  preference: number;
  ownershipShare: number; // fraction in [0, 1]
}

/**
 * RT119-01: Pure exact allocator given a fixed set of converted preferred classes!
 * Respects seniority tiers (pari-passu within tier) AND iteratively enforces all participation caps.
 */
function allocateFixedConversion(
  tranches: SimTranche[],
  exitProceeds: number,
  converted: Set<number>,
): Map<number, number> {
  const trial = new Map<number, number>();
  for (const t of tranches) trial.set(t.idx, 0);
  if (exitProceeds <= 0 || tranches.length === 0) return trial;
  let remaining = exitProceeds;

  // Step 1: Distribute liquidation preferences in seniority tier order (excluding converted preferred & common)
  const activePrefTiers = [
    ...new Set(tranches.filter((t) => !t.isCommon && !converted.has(t.idx) && t.preference > 0).map((t) => t.seniorityRank)),
  ].sort((a, b) => a - b);

  for (const rank of activePrefTiers) {
    if (remaining <= 1e-9) break;
    const tier = tranches.filter((t) => !t.isCommon && !converted.has(t.idx) && t.seniorityRank === rank && t.preference > 0);
    const tierPrefSum = tier.reduce((a, b) => a + b.preference, 0);
    if (tierPrefSum <= 0) continue;
    if (remaining >= tierPrefSum) {
      for (const t of tier) trial.set(t.idx, t.preference);
      remaining -= tierPrefSum;
    } else {
      for (const t of tier) trial.set(t.idx, remaining * (t.preference / tierPrefSum));
      remaining = 0;
    }
  }

  // Step 2: Distribute residual pro-rata among Common + Converted Preferred + Participating Preferred,
  // iteratively enforcing all participation caps!
  const eligible = tranches.filter((t) => t.isCommon || converted.has(t.idx) || t.participating);
  const cappedOut = new Set<number>();
  // Pre-cap any participating class whose cap is already met/exceeded by its preference
  for (const t of eligible) {
    if (!t.isCommon && !converted.has(t.idx) && t.participating && t.participationCap !== undefined) {
      if ((trial.get(t.idx) ?? 0) >= t.participationCap - 1e-9) {
        cappedOut.add(t.idx);
      }
    }
  }

  for (let capIter = 0; capIter <= eligible.length + 2 && remaining > 1e-7; capIter++) {
    const pool = eligible.filter((t) => !cappedOut.has(t.idx));
    const poolShare = pool.reduce((a, b) => a + b.ownershipShare, 0);
    if (poolShare <= 0) break;
    let hitCap = false;
    for (const t of pool) {
      if (!t.isCommon && !converted.has(t.idx) && t.participating && t.participationCap !== undefined) {
        const cur = trial.get(t.idx) ?? 0;
        const headroom = Math.max(0, t.participationCap - cur);
        const rawSlice = remaining * (t.ownershipShare / poolShare);
        if (rawSlice > headroom + 1e-7) {
          trial.set(t.idx, cur + headroom);
          remaining -= headroom;
          cappedOut.add(t.idx);
          hitCap = true;
        }
      }
    }
    if (!hitCap) {
      for (const t of pool) {
        trial.set(t.idx, (trial.get(t.idx) ?? 0) + remaining * (t.ownershipShare / poolShare));
      }
      remaining = 0;
    }
  }

  return trial;
}

/**
 * RT119-01 + RT119-02: Exact Multi-Tier Liquidation Waterfall & Pure-Strategy Nash Rational Conversion Equilibrium Solver!
 * Solves exact payouts where:
 *  - No unconverted convertible preferred class (non-participating or capped participating) can strictly increase its payout by converting; AND
 *  - No converted preferred class can strictly increase its payout by un-converting back to preference!
 */
function simulateExactWaterfallPayouts(tranches: SimTranche[], exitProceeds: number): Map<number, number> {
  const zeroMap = new Map<number, number>();
  for (const t of tranches) zeroMap.set(t.idx, 0);
  if (exitProceeds <= 0 || tranches.length === 0) return zeroMap;

  const convertible = tranches.filter((t) => !t.isCommon && (!t.participating || t.participationCap !== undefined));
  const EPS = Math.max(1e-4, exitProceeds * 1e-9);

  // Exact Nash equilibrium subset search for up to 14 convertible preferred tranches (2^14 = 16,384 subsets -> <5ms!)
  if (convertible.length <= 14) {
    const k = convertible.length;
    const totalMasks = 1 << k;
    const allocCache = new Map<number, Map<number, number>>();
    const getAlloc = (mask: number): Map<number, number> => {
      let res = allocCache.get(mask);
      if (res) return res;
      const convSet = new Set<number>();
      for (let bit = 0; bit < k; bit++) {
        if ((mask & (1 << bit)) !== 0) convSet.add(convertible[bit]!.idx);
      }
      res = allocateFixedConversion(tranches, exitProceeds, convSet);
      allocCache.set(mask, res);
      return res;
    };

    const nashEquilibria: Array<{ mask: number; alloc: Map<number, number>; prefSum: number; seniorScore: number }> = [];
    for (let mask = 0; mask < totalMasks; mask++) {
      const alloc = getAlloc(mask);
      let isNash = true;
      for (let bit = 0; bit < k; bit++) {
        const t = convertible[bit]!;
        const altMask = mask ^ (1 << bit);
        const altAlloc = getAlloc(altMask);
        if ((altAlloc.get(t.idx) ?? 0) > (alloc.get(t.idx) ?? 0) + EPS) {
          isNash = false;
          break;
        }
      }
      if (isNash) {
        const prefSum = tranches.filter((t) => !t.isCommon).reduce((a, t) => a + (alloc.get(t.idx) ?? 0), 0);
        // Tie-break favoring more senior classes' payouts when multiple equilibria exist
        const seniorScore = tranches
          .filter((t) => !t.isCommon)
          .reduce((a, t) => a + (alloc.get(t.idx) ?? 0) / (t.seniorityRank + 1), 0);
        nashEquilibria.push({ mask, alloc, prefSum, seniorScore });
      }
    }

    if (nashEquilibria.length > 0) {
      nashEquilibria.sort((a, b) => (b.prefSum - a.prefSum) || (b.seniorScore - a.seniorScore));
      return nashEquilibria[0]!.alloc;
    }
  }

  // Fallback for huge cap tables (>14 convertible classes): single-player best-response allowing BOTH conversion AND un-conversion!
  const converted = new Set<number>();
  let lastTrial = allocateFixedConversion(tranches, exitProceeds, converted);
  for (let iter = 0; iter < Math.max(30, convertible.length * 4); iter++) {
    let bestGain = EPS;
    let bestToggleIdx = -1;
    for (const t of convertible) {
      const alt = new Set(converted);
      if (alt.has(t.idx)) alt.delete(t.idx);
      else alt.add(t.idx);
      const altAlloc = allocateFixedConversion(tranches, exitProceeds, alt);
      const gain = (altAlloc.get(t.idx) ?? 0) - (lastTrial.get(t.idx) ?? 0);
      if (gain > bestGain) {
        bestGain = gain;
        bestToggleIdx = t.idx;
      }
    }
    if (bestToggleIdx === -1) return lastTrial;
    if (converted.has(bestToggleIdx)) converted.delete(bestToggleIdx);
    else converted.add(bestToggleIdx);
    lastTrial = allocateFixedConversion(tranches, exitProceeds, converted);
  }
  return lastTrial;
}

function scoreToWfGrade(score: number): WaterfallAuditMetrics["waterfallGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runWaterfallExitAudit(
  input: WaterfallAuditInput,
  options: WaterfallAuditOptions = {},
): WaterfallExitReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "waterfall_model.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const optWarnings: string[] = [];

  // RT119-18: Validate negative options.exitProceeds explicitly instead of silently ignoring!
  let validExitProceedsOpt: number | undefined;
  if (options.exitProceeds !== undefined) {
    if (Number.isFinite(options.exitProceeds) && options.exitProceeds >= 0) {
      validExitProceedsOpt = options.exitProceeds;
    } else {
      optWarnings.push(`Ignored invalid negative/non-finite exitProceeds override (${String(options.exitProceeds)}).`);
    }
  }

  const parsed =
    (input.xlsxModel ? parseWaterfallWorkbook(input.xlsxModel, options.currency, validExitProceedsOpt) : null) ??
    (input.pdfDoc ? parseWaterfallPdf(input.pdfDoc, options.currency) : null);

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
        trancheCount: 0,
        preferredTrancheCount: 0,
        hasParticipatingPreferred: false,
        waterfallScore: 0,
        waterfallGrade: "N/A",
      },
      tranches: [],
      checks: [],
      warnings: [...optWarnings, "No Venture Liquidation Preference / Exit Proceeds Waterfall table detected."],
    };
  }

  const ccy = parsed.currency;
  const warnings = [...optWarnings, ...parsed.warnings];
  const checks: WaterfallAuditCheck[] = [];
  let seq = 1;
  const pushCheck = (c: Omit<WaterfallAuditCheck, "id" | "currency">) => {
    checks.push({ id: `WF-${seq++}`, currency: ccy, ...c });
  };

  const sumReportedProceeds = parsed.tranches.reduce((a, t) => a + (t.reportedProceeds?.value ?? 0), 0);
  const hasAnyReportedProceeds = parsed.tranches.some((t) => t.reportedProceeds !== undefined);
  const totalExitProceeds =
    validExitProceedsOpt !== undefined
      ? validExitProceedsOpt
      : parsed.headerExitProceeds?.value ?? parsed.rowTotalExitProceeds?.value ?? (hasAnyReportedProceeds ? sumReportedProceeds : undefined);

  // RT119-12: Enforce IEEE-754 float epsilon floor even when options.materiality === 0!
  const defaultTol = Math.max(100, parsed.moneyScale * 0.0005);
  const floatEpsFloor = Math.max(1e-6, (totalExitProceeds ?? 1) * 1e-9);
  const tol =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? Math.max(floatEpsFloor, options.materiality)
      : defaultTol;

  for (const fe of parsed.formulaErrors) {
    pushCheck({
      kind: "WF_EVAL_ERROR",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      trancheName: fe.tranche,
      title: `Formula Error in ${fe.tranche} (${fe.colLabel})`,
      detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluates to ${fe.raw}.`,
      unit: "MONEY",
      refs: [fe.ref],
    });
  }

  // RT119-18: Validate negative inputs on tranches (investedCapital, statedPreference, liqMultipleX, participationCap, shares, reportedProceeds)
  for (const t of parsed.tranches) {
    if (t.investedCapital && t.investedCapital.value < 0) {
      pushCheck({
        kind: "WF_PREFERENCE_CALC",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Negative Invested Capital`,
        detail: `${t.name} reports negative Invested Capital (${formatWaterfallMoney(t.investedCapital.value, ccy)}).`,
        expectedValue: 0,
        actualValue: t.investedCapital.value,
        variance: t.investedCapital.value,
        unit: "MONEY",
        refs: [t.investedCapital.ref],
      });
    }
    if (t.statedPreference && t.statedPreference.value < 0) {
      pushCheck({
        kind: "WF_PREFERENCE_CALC",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Negative Stated Liquidation Preference`,
        detail: `${t.name} reports negative Liquidation Preference (${formatWaterfallMoney(t.statedPreference.value, ccy)}).`,
        expectedValue: 0,
        actualValue: t.statedPreference.value,
        variance: t.statedPreference.value,
        unit: "MONEY",
        refs: [t.statedPreference.ref],
      });
    }
    if (t.liqMultipleX < 0) {
      pushCheck({
        kind: "WF_PREFERENCE_CALC",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Negative Liquidation Multiple`,
        detail: `${t.name} reports negative Liquidation Multiple (${t.liqMultipleX.toFixed(2)}×).`,
        expectedValue: 0,
        actualValue: t.liqMultipleX,
        variance: t.liqMultipleX,
        unit: "MULTIPLE",
        refs: t.multRef ? [t.multRef] : [],
      });
    }
    if (t.shares && t.shares.value < 0) {
      pushCheck({
        kind: "WF_OWNERSHIP_FOOTING",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Negative Share Count`,
        detail: `${t.name} reports negative FD Shares (${t.shares.value.toLocaleString("en-US")}).`,
        expectedValue: 0,
        actualValue: t.shares.value,
        variance: t.shares.value,
        unit: "SHARES",
        refs: [t.shares.ref],
      });
    }
    if (t.reportedProceeds && t.reportedProceeds.value < 0) {
      pushCheck({
        kind: "WF_WATERFALL_FOOTING",
        status: "FAIL",
        severity: "CRITICAL",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Negative Exit Proceeds`,
        detail: `${t.name} reports negative Exit Proceeds (${formatWaterfallMoney(t.reportedProceeds.value, ccy)}).`,
        expectedValue: 0,
        actualValue: t.reportedProceeds.value,
        variance: t.reportedProceeds.value,
        unit: "MONEY",
        refs: [t.reportedProceeds.ref],
      });
    }
    if (t.participationCap && t.participationCap.value < 0) {
      pushCheck({
        kind: "WF_PREFERENCE_CALC",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Negative Participation Cap`,
        detail: `${t.name} reports a negative participation cap (${t.participationCap.value}).`,
        expectedValue: 0,
        actualValue: t.participationCap.value,
        variance: t.participationCap.value,
        unit: t.participationCap.kind === "MONEY" ? "MONEY" : "MULTIPLE",
        refs: t.participationCap.ref ? [t.participationCap.ref] : [],
      });
    } else if (
      t.participating &&
      t.participationCap?.kind === "MULTIPLE" &&
      t.liqMultipleX > 0 &&
      t.participationCap.value < t.liqMultipleX - 1e-9
    ) {
      pushCheck({
        kind: "WF_OVERHANG_WATCH",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Participation Cap (${t.participationCap.value.toFixed(2)}×) Below Liquidation Multiple (${t.liqMultipleX.toFixed(2)}×)`,
        detail: `${t.name} states a participation cap lower than its liquidation preference multiple; verify term sheet cap definition.`,
        expectedValue: t.liqMultipleX,
        actualValue: t.participationCap.value,
        variance: t.participationCap.value - t.liqMultipleX,
        unit: "MULTIPLE",
        refs: [...(t.participationCap.ref ? [t.participationCap.ref] : []), ...(t.multRef ? [t.multRef] : [])],
      });
    }
  }

  // 1. Waterfall Proceeds Footing: Sum(Tranche Proceeds) === Total Exit Proceeds!
  if (
    totalExitProceeds !== undefined &&
    hasAnyReportedProceeds &&
    (parsed.headerExitProceeds !== undefined || parsed.rowTotalExitProceeds !== undefined || validExitProceedsOpt !== undefined)
  ) {
    const diff = sumReportedProceeds - totalExitProceeds;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "WF_WATERFALL_FOOTING",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      trancheName: "Total Waterfall",
      title: "Exit Waterfall Proceeds Footing (Sum of Tranches === Exit Value)",
      detail: `Sum of tranche payouts (${formatWaterfallMoney(sumReportedProceeds, ccy)}) vs Total Exit Proceeds (${formatWaterfallMoney(totalExitProceeds, ccy)}); variance ${formatWaterfallMoney(diff, ccy)}.`,
      expectedValue: totalExitProceeds,
      actualValue: sumReportedProceeds,
      variance: diff,
      unit: "MONEY",
      refs: [
        ...(parsed.headerExitProceeds ? [parsed.headerExitProceeds.ref] : parsed.rowTotalExitProceeds ? [parsed.rowTotalExitProceeds.ref] : []),
        ...parsed.tranches.filter((t) => t.reportedProceeds).map((t) => t.reportedProceeds!.ref),
      ],
    });
  }

  // RT119-14: Reconcile Grand Total row Exit Proceeds when BOTH headerExitProceeds and rowTotalExitProceeds exist!
  if (parsed.rowTotalExitProceeds && hasAnyReportedProceeds && (parsed.headerExitProceeds !== undefined || validExitProceedsOpt !== undefined)) {
    const diff = sumReportedProceeds - parsed.rowTotalExitProceeds.value;
    if (Math.abs(diff) > tol) {
      pushCheck({
        kind: "WF_WATERFALL_FOOTING",
        status: "FAIL",
        severity: "CRITICAL",
        sheetName: parsed.sheetName,
        trancheName: "Total Waterfall",
        title: "Total Row Exit Proceeds Footing Mismatch",
        detail: `Total row reports ${formatWaterfallMoney(parsed.rowTotalExitProceeds.value, ccy)} vs sum of tranche payouts ${formatWaterfallMoney(sumReportedProceeds, ccy)} (var ${formatWaterfallMoney(diff, ccy)}).`,
        expectedValue: sumReportedProceeds,
        actualValue: parsed.rowTotalExitProceeds.value,
        variance: parsed.rowTotalExitProceeds.value - sumReportedProceeds,
        unit: "MONEY",
        refs: [parsed.rowTotalExitProceeds.ref, ...parsed.tranches.filter((t) => t.reportedProceeds).map((t) => t.reportedProceeds!.ref)],
      });
    }
  }

  // 2. Ownership %, Share Count & Total Preference Stack Footing!
  const sumShares = parsed.tranches.reduce((a, t) => a + Math.max(0, t.shares?.value ?? 0), 0);
  const hasShares = parsed.tranches.some((t) => t.shares !== undefined);
  if (hasShares && parsed.totalShares) {
    const diff = sumShares - parsed.totalShares.value;
    const ok = Math.abs(diff) <= Math.max(1, Math.abs(parsed.totalShares.value) * 1e-4);
    pushCheck({
      kind: "WF_OWNERSHIP_FOOTING",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      trancheName: "Cap Table",
      title: "Fully Diluted Share Count Footing",
      detail: `Sum of class shares (${sumShares.toLocaleString("en-US")}) vs Total FD Shares (${parsed.totalShares.value.toLocaleString("en-US")}).`,
      expectedValue: parsed.totalShares.value,
      actualValue: sumShares,
      variance: diff,
      unit: "SHARES",
      refs: [parsed.totalShares.ref, ...parsed.tranches.filter((t) => t.shares).map((t) => t.shares!.ref)],
    });
  }

  const hasOwnershipPct = parsed.tranches.some((t) => t.ownershipPct !== undefined);
  const sumOwnPct = parsed.tranches.reduce((a, t) => a + (t.ownershipPct?.value ?? 0), 0);
  if (hasOwnershipPct) {
    // RT119-18: Tighten ownership footing tolerance to 0.05 pp!
    const diff = sumOwnPct - 100;
    const ok = Math.abs(diff) <= 0.05;
    pushCheck({
      kind: "WF_OWNERSHIP_FOOTING",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      trancheName: "Cap Table",
      title: "Fully Diluted Ownership % Footing (Must Sum to 100.0%)",
      detail: `Sum of tranche ownership percentages = ${sumOwnPct.toFixed(2)}% vs 100.00% (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)} pp).`,
      expectedValue: 100,
      actualValue: sumOwnPct,
      variance: diff,
      unit: "PCT",
      refs: parsed.tranches.filter((t) => t.ownershipPct).map((t) => t.ownershipPct!.ref),
    });

    // RT119-14: Reconcile Grand Total row Ownership %!
    if (parsed.totalOwnershipPct && Math.abs(parsed.totalOwnershipPct.value - sumOwnPct) > 0.05) {
      const tDiff = parsed.totalOwnershipPct.value - sumOwnPct;
      pushCheck({
        kind: "WF_OWNERSHIP_FOOTING",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        trancheName: "Cap Table",
        title: "Total Row Ownership % Footing Mismatch",
        detail: `Total row reports ${parsed.totalOwnershipPct.value.toFixed(2)}% vs sum of class ownership ${sumOwnPct.toFixed(2)}% (var ${tDiff >= 0 ? "+" : ""}${tDiff.toFixed(2)} pp).`,
        expectedValue: sumOwnPct,
        actualValue: parsed.totalOwnershipPct.value,
        variance: tDiff,
        unit: "PCT",
        refs: [parsed.totalOwnershipPct.ref],
      });
    }
  }

  // RT119-14: Reconcile Grand Total row Liquidation Preference!
  const sumStatedPref = parsed.tranches.reduce((a, t) => a + (!t.isCommon ? Math.max(0, t.statedPreference?.value ?? 0) : 0), 0);
  if (parsed.totalPreference && parsed.tranches.some((t) => !t.isCommon && t.statedPreference !== undefined)) {
    const pDiff = parsed.totalPreference.value - sumStatedPref;
    if (Math.abs(pDiff) > tol) {
      pushCheck({
        kind: "WF_PREFERENCE_CALC",
        status: "FAIL",
        severity: "HIGH",
        sheetName: parsed.sheetName,
        trancheName: "Preference Stack",
        title: "Total Row Liquidation Preference Footing Mismatch",
        detail: `Total row reports ${formatWaterfallMoney(parsed.totalPreference.value, ccy)} vs sum of preferred tranches ${formatWaterfallMoney(sumStatedPref, ccy)} (var ${formatWaterfallMoney(pDiff, ccy)}).`,
        expectedValue: sumStatedPref,
        actualValue: parsed.totalPreference.value,
        variance: pDiff,
        unit: "MONEY",
        refs: [parsed.totalPreference.ref],
      });
    }
  }

  // 3. Stated Preference Check: Liquidation Preference === Invested Capital × Multiple
  for (const t of parsed.tranches) {
    if (!t.isCommon && !t.isWarrant && t.investedCapital && t.statedPreference && t.investedCapital.value >= 0 && t.statedPreference.value >= 0 && t.liqMultipleX >= 0) {
      const expectedPref = t.investedCapital.value * t.liqMultipleX;
      const diff = t.statedPreference.value - expectedPref;
      const ok = Math.abs(diff) <= tol;
      pushCheck({
        kind: "WF_PREFERENCE_CALC",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Stated Liquidation Preference (${t.liqMultipleX.toFixed(1)}× Invested)`,
        detail: `${formatWaterfallMoney(t.investedCapital.value, ccy)} × ${t.liqMultipleX.toFixed(2)}× = ${formatWaterfallMoney(expectedPref, ccy)} vs Stated Preference ${formatWaterfallMoney(t.statedPreference.value, ccy)}.`,
        expectedValue: expectedPref,
        actualValue: t.statedPreference.value,
        variance: diff,
        unit: "MONEY",
        refs: [t.investedCapital.ref, t.statedPreference.ref, ...(t.multRef ? [t.multRef] : [])],
      });
    }
  }

  // 4. Exact Multi-Tier Waterfall Payout Simulation!
  const simInputs: SimTranche[] = [];
  const resolvedCapAmounts = new Map<number, number | undefined>();
  const resolvedCapMultiples = new Map<number, number | undefined>();

  parsed.tranches.forEach((t, idx) => {
    const ownershipShare =
      t.ownershipPct !== undefined
        ? t.ownershipPct.value / 100
        : t.shares !== undefined && sumShares > 0
          ? t.shares.value / sumShares
          : 0;
    const rawPref = t.isCommon || t.isWarrant
      ? 0
      : (t.statedPreference?.value ?? (t.investedCapital ? t.investedCapital.value * t.liqMultipleX : 0));
    const pref = Math.max(0, rawPref);

    // RT119-08: Resolve dollar OR multiple participation cap (with investedCapital fallback from statedPreference / liqMultipleX!)
    let capAmount: number | undefined;
    let capMultX: number | undefined;
    if (t.participating && t.participationCap && t.participationCap.value >= 0) {
      if (t.participationCap.kind === "MONEY") {
        capAmount = t.participationCap.value;
        if (t.investedCapital && t.investedCapital.value > 0) {
          capMultX = capAmount / t.investedCapital.value;
        }
      } else {
        capMultX = t.participationCap.value;
        const baseInvested =
          t.investedCapital && t.investedCapital.value > 0
            ? t.investedCapital.value
            : pref > 0 && t.liqMultipleX > 0
              ? pref / t.liqMultipleX
              : undefined;
        if (baseInvested !== undefined) {
          capAmount = baseInvested * capMultX;
        } else {
          warnings.push(`${t.name} specifies a ${capMultX.toFixed(2)}× participation cap, but neither Invested Capital nor Stated Preference is provided to compute the dollar cap.`);
        }
      }
    }
    resolvedCapAmounts.set(idx, capAmount);
    resolvedCapMultiples.set(idx, capMultX);

    simInputs.push({
      idx,
      isCommon: t.isCommon || t.isWarrant,
      seniorityRank: t.seniorityRank,
      participating: t.participating,
      participationCap: capAmount,
      preference: pref,
      ownershipShare: Math.max(0, ownershipShare),
    });
  });

  // RT119-15: Only simulate exact waterfall payouts when total ownership share reconciles cleanly to 100% (±1%)!
  const totalSimShare = simInputs.reduce((a, b) => a + b.ownershipShare, 0);
  const canSimulate = totalExitProceeds !== undefined && Math.abs(totalSimShare - 1.0) <= 0.01;
  if (totalExitProceeds !== undefined && !canSimulate && totalSimShare > 0) {
    warnings.push(
      `Skipped exact waterfall payout simulation because total tranche ownership (${(totalSimShare * 100).toFixed(2)}%) does not foot to 100.0% (±1.0 pp); reconcile cap table ownership first.`,
    );
  }
  const simulatedMap = canSimulate ? simulateExactWaterfallPayouts(simInputs, totalExitProceeds!) : new Map<number, number>();

  const snapshots: WaterfallTrancheSnapshot[] = [];
  let totalInvested = 0;
  let totalPref = 0;
  let commonPayout = 0;
  let hasParticipating = false;

  parsed.tranches.forEach((t, idx) => {
    const simPay = canSimulate ? simulatedMap.get(idx) : undefined;
    const effPay = t.reportedProceeds?.value ?? simPay;
    const impliedMoic = t.investedCapital && t.investedCapital.value > 0 && effPay !== undefined ? effPay / t.investedCapital.value : undefined;
    const impliedPps = t.shares && t.shares.value > 0 && effPay !== undefined ? effPay / t.shares.value : undefined;
    const effPref =
      t.isCommon || t.isWarrant
        ? 0
        : Math.max(0, t.statedPreference?.value ?? (t.investedCapital && t.investedCapital.value > 0 ? t.investedCapital.value * Math.max(0, t.liqMultipleX) : 0));

    if (!t.isCommon && !t.isWarrant) {
      if (t.investedCapital && t.investedCapital.value > 0) totalInvested += t.investedCapital.value;
      totalPref += effPref;
      if (t.participating) hasParticipating = true;
    } else if (effPay !== undefined) {
      commonPayout += effPay;
    }

    const capAmount = resolvedCapAmounts.get(idx);
    const capX = resolvedCapMultiples.get(idx);
    const hasCap = t.participationCap !== undefined;

    snapshots.push({
      sheetName: t.sheetName,
      currency: ccy,
      name: t.name,
      isCommon: t.isCommon,
      seniorityRank: t.seniorityRank,
      participating: t.participating,
      participationCapX: capX,
      participationCapAmount: capAmount,
      liquidationMultipleX: t.liqMultipleX,
      investedCapital: t.investedCapital?.value,
      statedPreference: effPref > 0 ? effPref : undefined,
      shares: t.shares?.value,
      ownershipPct: t.ownershipPct?.value ?? (t.shares && sumShares > 0 ? (t.shares.value / sumShares) * 100 : undefined),
      reportedProceeds: t.reportedProceeds?.value,
      simulatedProceeds: simPay,
      reportedMoic: t.reportedMoic?.value,
      impliedMoic,
      reportedPps: t.reportedPps?.value,
      impliedPps,
    });

    // Reconcile reported tranche payout against exact simulated waterfall payout!
    if (canSimulate && simPay !== undefined && t.reportedProceeds !== undefined) {
      const diff = t.reportedProceeds.value - simPay;
      const ok = Math.abs(diff) <= tol;
      // RT119-24: Check capX !== undefined (not truthy) so 0x cap isn't mislabeled uncapped!
      const capLabel =
        t.participationCap !== undefined
          ? t.participationCap.kind === "MONEY"
            ? `${formatWaterfallMoney(t.participationCap.value, ccy)}-Capped Participating`
            : `${t.participationCap.value}×-Capped Participating`
          : "Participating";
      pushCheck({
        kind: "WF_EXACT_PAYOUT_SIMULATION",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "CRITICAL",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Exact Waterfall Payout Proof`,
        detail: `Exact ${t.isCommon ? "Common" : t.isWarrant ? "Warrant" : `Rank-${t.seniorityRank} ${t.participating ? capLabel : "Non-Participating"}`} payout = ${formatWaterfallMoney(simPay, ccy)} vs Reported ${formatWaterfallMoney(t.reportedProceeds.value, ccy)} (var ${formatWaterfallMoney(diff, ccy)}).`,
        expectedValue: simPay,
        actualValue: t.reportedProceeds.value,
        variance: diff,
        unit: "MONEY",
        refs: [
          t.reportedProceeds.ref,
          ...(t.statedPreference ? [t.statedPreference.ref] : []),
          ...(t.ownershipPct ? [t.ownershipPct.ref] : []),
        ],
      });
    }

    // 5. MOIC & Exit PPS Proofs (RT119-17: Relative + small-abs tolerance + check bogus reported values when denominator <= 0!)
    if (t.reportedMoic) {
      if (impliedMoic !== undefined) {
        const diff = t.reportedMoic.value - impliedMoic;
        const moicTol = Math.max(0.005, 0.005 * Math.abs(impliedMoic));
        const ok = Math.abs(diff) <= moicTol;
        pushCheck({
          kind: "WF_MOIC_AND_PPS_PROOF",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "HIGH",
          sheetName: parsed.sheetName,
          trancheName: t.name,
          title: `${t.name} — Investor MOIC Proof`,
          detail: `Proceeds ÷ Invested = ${impliedMoic.toFixed(2)}× vs Reported ${t.reportedMoic.value.toFixed(2)}×.`,
          expectedValue: impliedMoic,
          actualValue: t.reportedMoic.value,
          variance: diff,
          unit: "MULTIPLE",
          refs: [t.reportedMoic.ref, ...(t.reportedProceeds ? [t.reportedProceeds.ref] : []), ...(t.investedCapital ? [t.investedCapital.ref] : [])],
        });
      } else if (t.investedCapital !== undefined && t.investedCapital.value <= 0 && Math.abs(t.reportedMoic.value) > 1e-6) {
        pushCheck({
          kind: "WF_MOIC_AND_PPS_PROOF",
          status: "FAIL",
          severity: "HIGH",
          sheetName: parsed.sheetName,
          trancheName: t.name,
          title: `${t.name} — Undefined MOIC with Zero/Negative Invested Capital`,
          detail: `${t.name} reports ${t.reportedMoic.value.toFixed(2)}× MOIC despite zero/non-positive Invested Capital.`,
          expectedValue: 0,
          actualValue: t.reportedMoic.value,
          variance: t.reportedMoic.value,
          unit: "MULTIPLE",
          refs: [t.reportedMoic.ref, t.investedCapital.ref],
        });
      }
    }

    if (t.reportedPps) {
      if (impliedPps !== undefined) {
        const diff = t.reportedPps.value - impliedPps;
        const ppsTol = Math.max(0.005, 0.005 * Math.abs(impliedPps));
        const ok = Math.abs(diff) <= ppsTol;
        pushCheck({
          kind: "WF_MOIC_AND_PPS_PROOF",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "HIGH",
          sheetName: parsed.sheetName,
          trancheName: t.name,
          title: `${t.name} — Exit Price Per Share Proof`,
          detail: `Proceeds ÷ Shares = ${formatWaterfallPrice(impliedPps, ccy)} vs Reported ${formatWaterfallPrice(t.reportedPps.value, ccy)}.`,
          expectedValue: impliedPps,
          actualValue: t.reportedPps.value,
          variance: diff,
          unit: "PRICE",
          refs: [t.reportedPps.ref, ...(t.reportedProceeds ? [t.reportedProceeds.ref] : []), ...(t.shares ? [t.shares.ref] : [])],
        });
      } else if (t.shares !== undefined && t.shares.value <= 0 && Math.abs(t.reportedPps.value) > 1e-6) {
        pushCheck({
          kind: "WF_MOIC_AND_PPS_PROOF",
          status: "FAIL",
          severity: "HIGH",
          sheetName: parsed.sheetName,
          trancheName: t.name,
          title: `${t.name} — Undefined Exit PPS with Zero/Negative Share Count`,
          detail: `${t.name} reports ${formatWaterfallPrice(t.reportedPps.value, ccy)} Exit PPS despite zero/non-positive FD Shares.`,
          expectedValue: 0,
          actualValue: t.reportedPps.value,
          variance: t.reportedPps.value,
          unit: "PRICE",
          refs: [t.reportedPps.ref, t.shares.ref],
        });
      }
    }

    // 6. Toxic / Structural Overhang Watches (>1.5x Liq Multiple or Uncapped Participating Preferred!)
    if (!t.isCommon && !t.isWarrant && t.liqMultipleX > 1.5) {
      pushCheck({
        kind: "WF_OVERHANG_WATCH",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Senior >1.5× Liquidation Multiple (${t.liqMultipleX.toFixed(1)}×)`,
        detail: `${t.name} carries a ${t.liqMultipleX.toFixed(1)}× liquidation preference multiple (market standard is 1.0×), creating junior/common dilution overhang.`,
        expectedValue: 1.0,
        actualValue: t.liqMultipleX,
        variance: t.liqMultipleX - 1.0,
        unit: "MULTIPLE",
        refs: t.multRef ? [t.multRef] : t.statedPreference ? [t.statedPreference.ref] : [],
      });
    }
    if (!t.isCommon && !t.isWarrant && t.participating && !hasCap) {
      pushCheck({
        kind: "WF_OVERHANG_WATCH",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        trancheName: t.name,
        title: `${t.name} — Uncapped Participating Preferred (Double-Dip Structure)`,
        detail: `${t.name} is uncapped Participating Preferred (receives full preference PLUS pro-rata common residual at every exit price).`,
        unit: "MONEY",
        refs: t.partRef ? [t.partRef] : [],
      });
    }
  });

  // RT119-24: Also flag $0 exit underwater overhang when preference stack > 0, and fall back to investedCapital refs!
  const prefRefs = parsed.tranches
    .filter((t) => !t.isCommon && (t.statedPreference || t.investedCapital))
    .map((t) => (t.statedPreference ?? t.investedCapital)!.ref);

  const overhangPct = totalExitProceeds !== undefined && totalExitProceeds > 0 ? (totalPref / totalExitProceeds) * 100 : undefined;
  if (totalExitProceeds === 0 && totalPref > 0) {
    pushCheck({
      kind: "WF_OVERHANG_WATCH",
      status: "WARNING",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      trancheName: "Preference Stack",
      title: "Total Wipeout / $0 Exit Underwater Preference Stack",
      detail: `Exit proceeds are $0 while liquidation preference stack stands at ${formatWaterfallMoney(totalPref, ccy)} (100% wipeout for Common & Preferred).`,
      expectedValue: 50,
      actualValue: 100,
      variance: 50,
      unit: "PCT",
      refs: prefRefs,
    });
  } else if (overhangPct !== undefined && overhangPct > 50) {
    pushCheck({
      kind: "WF_OVERHANG_WATCH",
      status: "WARNING",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      trancheName: "Preference Stack",
      title: `Preference Overhang Warning (${overhangPct.toFixed(1)}% of Exit Proceeds)`,
      detail: `Total stated liquidation preference (${formatWaterfallMoney(totalPref, ccy)}) exceeds 50% of exit proceeds (${formatWaterfallMoney(totalExitProceeds!, ccy)}), heavily compressing Common / Employee Option payouts.`,
      expectedValue: 50,
      actualValue: overhangPct,
      variance: overhangPct - 50,
      unit: "PCT",
      refs: prefRefs,
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: WaterfallExitReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let penalty = 0;
  for (const c of checks) {
    if (c.status === "FAIL") penalty += c.severity === "CRITICAL" ? 20 : 12;
    else if (c.status === "WARNING") penalty += c.severity === "HIGH" ? 10 : 6;
  }
  const waterfallScore = checks.length === 0 ? 0 : Math.max(0, Math.round(100 - penalty));

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency: ccy,
      trancheCount: snapshots.length,
      preferredTrancheCount: snapshots.filter((s) => !s.isCommon).length,
      totalExitProceeds,
      totalInvestedCapital: totalInvested > 0 ? totalInvested : undefined,
      totalLiquidationPreference: totalPref > 0 ? totalPref : undefined,
      preferenceOverhangPct: overhangPct,
      commonProceedsSharePct: totalExitProceeds && totalExitProceeds > 0 ? (commonPayout / totalExitProceeds) * 100 : undefined,
      hasParticipatingPreferred: hasParticipating,
      waterfallScore,
      waterfallGrade: checks.length === 0 ? "N/A" : scoreToWfGrade(waterfallScore),
    },
    tranches: snapshots,
    checks,
    warnings,
  };
}

export function renderWaterfallExitMarkdown(
  report: WaterfallExitReport,
  engagement?: EngagementMetadata,
): string {
  // RT119-22: Strip BiDi U+061C & U+00AD in addition to U+200B..U+2069, ANSI escapes & lone surrogates!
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
  // RT119-22: Pass raw currency into formatWaterfallMoney and escape ONCE via escMd (prevents double-escaping!)
  const rawCcy = m.currency || "USD";
  const fmt = (v: number | undefined, u: WaterfallAuditCheck["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(1)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "PRICE") return `${sgn}${formatWaterfallPrice(v, c)}`;
    if (u === "SHARES") return `${sgn}${Math.round(v).toLocaleString("en-US")}`;
    return `${sgn}${formatWaterfallMoney(v, c)}`;
  };
  const overhangStr =
    m.preferenceOverhangPct !== undefined && Number.isFinite(m.preferenceOverhangPct)
      ? `${m.preferenceOverhangPct.toFixed(1)}%`
      : "—";
  const commonShareStr =
    m.commonProceedsSharePct !== undefined && Number.isFinite(m.commonProceedsSharePct)
      ? `${m.commonProceedsSharePct.toFixed(1)}%`
      : "—";

  const lines: string[] = [
    "# Crossfoot Institutional Liquidation Preference & Exit Waterfall Audit Memo",
    "",
    `- **Company / Deal:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Exit / Scenario:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **Waterfall Audit Score:** **${m.waterfallScore}/100 (Grade ${m.waterfallGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    `- **Exit Proceeds:** ${m.totalExitProceeds !== undefined && Number.isFinite(m.totalExitProceeds) ? escMd(formatWaterfallMoney(m.totalExitProceeds, rawCcy)) : "—"} · **Preference Stack:** ${m.totalLiquidationPreference !== undefined && Number.isFinite(m.totalLiquidationPreference) ? escMd(formatWaterfallMoney(m.totalLiquidationPreference, rawCcy)) : "—"} (${overhangStr}) · **Common Share:** ${commonShareStr}`,
    "",
    "## Liquidation Waterfall Verification Checks",
    "| ID | Tranche | Check | Expected | Actual | Variance | Status | Detail |",
    "| --- | --- | --- | ---: | ---: | ---: | :---: | --- |",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.trancheName)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency || rawCcy, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency || rawCcy, false))} | ${escMd(fmt(c.variance, c.unit, c.currency || rawCcy, true))} | **${c.status}** | ${escMd(c.detail)} |`,
    );
  }
  // RT119-28: Include Waterfall Tranche Payout Stack table for full IC memo parity with _Crossfoot_WF_Stack!
  if (report.tranches.length > 0) {
    lines.push(
      "",
      "## Waterfall Tranche Payout Stack",
      "| Share Class | Tier | Terms | Invested | Stated Pref | Ownership % | Reported Proceeds | Exact Simulated | MOIC |",
      "| --- | --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |",
    );
    for (const t of report.tranches) {
      const terms = t.isCommon
        ? "Common"
        : t.participating
          ? t.participationCapX !== undefined
            ? `${t.liquidationMultipleX.toFixed(1)}× Part (${t.participationCapX.toFixed(1)}× Cap)`
            : t.participationCapAmount !== undefined
              ? `${t.liquidationMultipleX.toFixed(1)}× Part (${formatWaterfallMoney(t.participationCapAmount, t.currency)} Cap)`
              : `${t.liquidationMultipleX.toFixed(1)}× Uncapped Part`
          : `${t.liquidationMultipleX.toFixed(1)}× Non-Part`;
      lines.push(
        `| ${escMd(t.name)} | ${t.isCommon ? "Common" : `Tier ${t.seniorityRank}`} | ${escMd(terms)} | ${t.investedCapital !== undefined ? escMd(formatWaterfallMoney(t.investedCapital, t.currency)) : "—"} | ${t.statedPreference !== undefined ? escMd(formatWaterfallMoney(t.statedPreference, t.currency)) : "—"} | ${t.ownershipPct !== undefined && Number.isFinite(t.ownershipPct) ? `${t.ownershipPct.toFixed(1)}%` : "—"} | ${t.reportedProceeds !== undefined ? escMd(formatWaterfallMoney(t.reportedProceeds, t.currency)) : "—"} | ${t.simulatedProceeds !== undefined ? escMd(formatWaterfallMoney(t.simulatedProceeds, t.currency)) : "—"} | ${t.impliedMoic !== undefined && Number.isFinite(t.impliedMoic) ? `${t.impliedMoic.toFixed(2)}×` : "—"} |`,
      );
    }
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Warnings");
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n");
}
