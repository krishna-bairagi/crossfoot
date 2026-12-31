/**
 * Crossfoot v12.7.0 — ALL-TIME HISTORIC 1,400 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #5: Institutional LBO Returns, Sources & Uses, Debt Paydown &
 * PE Value Creation Attribution Bridge Engine (EBITDA Growth + Multiple Expansion + Deleveraging + Fees)
 *
 * Hardened against Round 117 Red-Team Audit (RT117-01 .. RT117-22):
 *  1. LBO_SOURCES_USES_BALANCE     — Total Sources === Total Uses + Sub-Line Footing Proofs (subtotal/% excluded, side-by-side & vertical)
 *  2. LBO_ENTRY_VALUATION          — Entry EV === Entry EBITDA × Entry Multiple, Entry Net Debt Proof, & Entry Equity Check Proof
 *  3. LBO_LEVERAGE_DEBT_CAPACITY   — Gross & Net Entry Leverage Proofs, Negative-EBITDA Debt Alert, & Credit Committee Guardrail (>6.0x / >7.5x)
 *  4. LBO_EXIT_VALUATION           — Exit EV === Exit EBITDA × Exit Multiple, Exit Net Debt Proof, Exit Equity & Sponsor Proceeds Waterfall, & Exit Leverage
 *  5. LBO_MOIC_PROOF               — Sponsor MOIC === (Exit Proceeds + Dividends) ÷ Entry Equity (distinguishes Sponsor vs Rollover Equity!)
 *  6. LBO_IRR_PROOF                — Exact Implied IRR === MOIC^(1 / HoldYears) − 1 Proof (handles 0x wipeout = -100%, finite guard, proportional dividend tolerance)
 *  7. LBO_VALUE_CREATION_BRIDGE    — EBITDA Growth + Multiple Expansion + Deleveraging + Transaction Fees Drag === Total Equity Gain (ZERO plug-shopping!)
 *  8. LBO_DEBT_PAYDOWN_DELEVERAGING— Cumulative FCF vs (Net Debt Paydown + Dividends) & Total Debt Paydown vs Net Debt Reduction Proofs
 *  + Full PDF Table Extraction (`parseLboPdf`) alongside Excel/CSV (`parseLboWorkbook`)!
 */

import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export type LboCheckKind =
  | "LBO_SOURCES_USES_BALANCE"
  | "LBO_ENTRY_VALUATION"
  | "LBO_LEVERAGE_DEBT_CAPACITY"
  | "LBO_EXIT_VALUATION"
  | "LBO_MOIC_PROOF"
  | "LBO_IRR_PROOF"
  | "LBO_VALUE_CREATION_BRIDGE"
  | "LBO_DEBT_PAYDOWN_DELEVERAGING"
  | "LBO_EVAL_ERROR";

export interface LboAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface LboAuditCheck {
  id: string;
  kind: LboCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  sheetName: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS";
  currency: string;
  refs: LboAuditRef[];
}

export interface LboValueCreationBridge {
  entryEquity: number;
  exitEquity: number;
  totalEquityGain: number;
  ebitdaGrowthValue: number;
  multipleExpansionValue: number;
  deleveragingAndCashValue: number;
  transactionFeesDragValue: number;
  impliedTotalGain: number;
  unexplainedPlug: number;
  ebitdaGrowthSharePct?: number;
  multipleExpansionSharePct?: number;
  deleveragingSharePct?: number;
  transactionFeesSharePct?: number;
}

export interface LboAuditMetrics {
  currency: string;
  holdYears?: number;
  totalSources?: number;
  totalUses?: number;
  entryEbitda?: number;
  entryMultipleX?: number;
  entryEv?: number;
  entryDebt?: number;
  entryCash?: number;
  entryNetDebt?: number;
  sponsorEntryEquity?: number;
  rolloverEquity?: number;
  totalEntryEquity?: number;
  transactionFees?: number;
  entryLeverageX?: number;
  entryNetLeverageX?: number;
  exitEbitda?: number;
  exitMultipleX?: number;
  exitEv?: number;
  exitDebt?: number;
  exitCash?: number;
  exitNetDebt?: number;
  exitLeverageX?: number;
  exitEquity?: number;
  sponsorExitProceeds?: number;
  interimDividends?: number;
  mipPromote?: number;
  cumulativeFcf?: number;
  reportedMoic?: number;
  impliedMoic?: number;
  reportedIrrPct?: number;
  impliedIrrPct?: number;
  lboScore: number; // 0..100
  lboGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface LboReturnsReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LboAuditMetrics;
  bridge?: LboValueCreationBridge;
  checks: LboAuditCheck[];
  warnings: string[];
}

export interface LboAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface LboAuditOptions {
  currency?: string;
  materiality?: number;
  holdYears?: number;
}

type LboFieldKey =
  | "TOTAL_SOURCES"
  | "SOURCE_SUB"
  | "TOTAL_USES"
  | "USE_SUB"
  | "ENTRY_EBITDA"
  | "ENTRY_MULTIPLE"
  | "ENTRY_EV"
  | "ENTRY_DEBT"
  | "ENTRY_CASH"
  | "ENTRY_NET_DEBT"
  | "SPONSOR_EQUITY"
  | "ROLLOVER_EQUITY"
  | "TRANSACTION_FEES"
  | "ENTRY_LEVERAGE"
  | "ENTRY_NET_LEVERAGE"
  | "EXIT_EBITDA"
  | "EXIT_MULTIPLE"
  | "EXIT_EV"
  | "EXIT_DEBT"
  | "EXIT_CASH"
  | "EXIT_NET_DEBT"
  | "EXIT_LEVERAGE"
  | "EXIT_EQUITY"
  | "SPONSOR_EXIT_PROCEEDS"
  | "INTERIM_DIVIDENDS"
  | "MIP_PROMOTE"
  | "CUM_FCF"
  | "TOTAL_DEBT_PAYDOWN"
  | "HOLD_YEARS"
  | "REPORTED_MOIC"
  | "REPORTED_IRR";

interface LboRawEntry {
  value: number;
  rawNumeric?: number;
  explicitPct?: boolean;
  ref: LboAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs: LboAuditRef[];
}

interface ParsedLboData {
  sheetName: string;
  currency: string;
  moneyScale: number;
  fields: Map<LboFieldKey, LboRawEntry>;
  formulaErrors: Array<{ label: string; raw: string; ref: LboAuditRef }>;
  warnings: string[];
}

const NON_MONEY_KEYS = new Set<LboFieldKey>([
  "ENTRY_MULTIPLE",
  "ENTRY_LEVERAGE",
  "ENTRY_NET_LEVERAGE",
  "EXIT_MULTIPLE",
  "EXIT_LEVERAGE",
  "HOLD_YEARS",
  "REPORTED_MOIC",
  "REPORTED_IRR",
]);

const TERMINAL_COL_KEYS = new Set<LboFieldKey>([
  "EXIT_EBITDA",
  "EXIT_MULTIPLE",
  "EXIT_EV",
  "EXIT_DEBT",
  "EXIT_CASH",
  "EXIT_NET_DEBT",
  "EXIT_LEVERAGE",
  "EXIT_EQUITY",
  "SPONSOR_EXIT_PROCEEDS",
  "CUM_FCF",
  "TOTAL_DEBT_PAYDOWN",
  "REPORTED_MOIC",
  "REPORTED_IRR",
]);

export function formatLboMoney(val: number, ccy = "USD"): string {
  if (!Number.isFinite(val)) return "—";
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

function isErrorToken(raw: string): boolean {
  return /^\s*#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA|ERR!)\s*$/i.test(raw);
}

function parseLboToken(raw: string, key: LboFieldKey, euLocale = false): { value: number; hasInlineMult: boolean; isPct: boolean } | null {
  const s0 = raw.trim();
  if (!s0 || s0 === "-" || s0 === "—" || s0 === "–" || /^n\/?a$/i.test(s0) || isErrorToken(s0)) return null;
  const isPct = s0.endsWith("%");
  let s = s0.replace(/%$/, "").replace(/[x×]\s*$/i, "").replace(/\s*(?:years?|yrs?)\s*$/i, "").trim();
  const ccyRe = /^(?:US\$|C\$|A\$|HK\$|CHF|EUR|GBP|JPY|INR|CAD|AUD|USD|[$€£¥₹])\s*/i;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) { neg = true; s = s.slice(1, -1).trim(); }
  s = s.replace(ccyRe, "");
  if (s.startsWith("-")) { neg = !neg; s = s.slice(1).trim(); }
  else if (s.startsWith("+")) s = s.slice(1).trim();
  s = s.replace(ccyRe, "");
  let mult = 1;
  let hasInlineMult = false;
  if (!NON_MONEY_KEYS.has(key)) {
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

function isPercentOrPerShareLabel(low: string): boolean {
  return /%|\bpct\b|\bpercent(?:age)?\b|\bper\s+share\b|\b\/\s*share\b|\bownership\s*%|\bshare\s+of\b|\bbps\b/i.test(low);
}

function classifyLboRow(rawLabel: string): { key: LboFieldKey; priority: number; additive?: boolean } | null {
  const low = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!low || low.length > 140) return null;

  // Sources & Uses Totals (RT117-09: exclude "Total Sources of Cash" from 13W cash-flow tables!)
  if (/\btotal\s+sources(?:\s+of\s+(?:funds|capital))?\b/i.test(low) && !/\bsources\s+of\s+cash\b|\boperating\s+sources\b/i.test(low)) {
    return { key: "TOTAL_SOURCES", priority: 5 };
  }
  if (/\btotal\s+uses(?:\s+of\s+(?:funds|capital))?\b/i.test(low) && !/\buses\s+of\s+cash\b/i.test(low)) {
    return { key: "TOTAL_USES", priority: 5 };
  }

  // Returns (MOIC, IRR, Hold Period) — RT117-09: exclude target/hurdle/pref/lender/mezz/implied/breakeven/downside/min/max
  const nonSponsorQualifier = /\b(?:hurdle|target|pref(?:erred)?|lender|mezz(?:anine)?|subordinated|implied|breakeven|break-even|downside|upside|min(?:imum)?|max(?:imum)?|benchmark|case)\b/i;
  if (
    (/\b(?:sponsor\s+|gross\s+|net\s+|exit\s+)?(?:moic|mom|money\s+multiple|cash-?on-?cash\s+multiple|equity\s+multiple)\b/i.test(low)) &&
    !/\b(?:entry|ev|ebitda|revenue)\b/i.test(low) &&
    !nonSponsorQualifier.test(low)
  ) {
    return { key: "REPORTED_MOIC", priority: /\bsponsor\b/i.test(low) ? 6 : /\bgross\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:sponsor\s+|gross\s+|net\s+)?irr\b/i.test(low) && !nonSponsorQualifier.test(low) && !/\b(?:debt|bond|yield|cost)\b/i.test(low)) {
    return { key: "REPORTED_IRR", priority: /\bsponsor\b/i.test(low) ? 6 : /\bgross\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:hold(?:ing)?\s+period|investment\s+horizon|years?\s+to\s+exit|exit\s+year)\b/i.test(low)) {
    return { key: "HOLD_YEARS", priority: /\bhold(?:ing)?\s+period|investment\s+horizon|years?\s+to\s+exit\b/i.test(low) ? 6 : 4 };
  }

  // Entry & Exit Multiples / Leverage (RT117-07 + RT117-19: separate Gross vs Net Entry Leverage & Exit Leverage!)
  if (/\b(?:entry|purchase)\s+(?:ev\s*\/\s*(?:ltm\s+)?ebitda\s+)?multiple\b|\bentry\s+ev\s*\/\s*(?:ltm\s+)?ebitda\b/i.test(low)) {
    return { key: "ENTRY_MULTIPLE", priority: 5 };
  }
  if (/\bexit\s+(?:ev\s*\/\s*(?:ltm\s+)?ebitda\s+)?multiple\b|\bexit\s+ev\s*\/\s*(?:ltm\s+)?ebitda\b/i.test(low)) {
    return { key: "EXIT_MULTIPLE", priority: 5 };
  }
  if (/\b(?:entry|opening|initial)\s+net\s+leverage\b|\bentry\s+net\s+debt\s*\/\s*ebitda\b/i.test(low)) {
    return { key: "ENTRY_NET_LEVERAGE", priority: 5 };
  }
  if (/\b(?:entry|opening|initial)\s+(?:total\s+|gross\s+)?leverage\b|\bentry\s+(?:total\s+)?debt\s*\/\s*ebitda\b/i.test(low)) {
    return { key: "ENTRY_LEVERAGE", priority: 5 };
  }
  if (/\b(?:exit|ending|terminal)\s+(?:total\s+|net\s+)?leverage\b|\bexit\s+(?:net\s+)?debt\s*\/\s*ebitda\b/i.test(low)) {
    return { key: "EXIT_LEVERAGE", priority: 5 };
  }

  // All remaining keys are monetary — reject `%`, `per share`, `ownership %`, `bps` rows! (RT117-09)
  if (isPercentOrPerShareLabel(low)) return null;

  // Entry / Purchase Valuation & Capital Structure
  if (/\b(?:entry|ltm|opening|initial)\s+(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/\bmultiple|\/|margin|growth\b/i.test(low)) {
    return { key: "ENTRY_EBITDA", priority: 5 };
  }
  if (/\b(?:entry|purchase|transaction)\s+(?:enterprise\s+value|\bev\b)\b/i.test(low) && !/\bmultiple|\/|ebitda\b/i.test(low)) {
    return { key: "ENTRY_EV", priority: 5 };
  }
  if (/\b(?:entry|opening|initial)\s+net\s+debt\b/i.test(low) && !/\bleverage|\/|ebitda\b/i.test(low)) {
    return { key: "ENTRY_NET_DEBT", priority: 5 };
  }
  if (/\b(?:entry|opening|initial|new|total\s+lbo)\s+(?:total\s+)?debt\b/i.test(low) && !/\b(?:exit|paydown|repayment|leverage|\/|interest|service)\b/i.test(low)) {
    return { key: "ENTRY_DEBT", priority: 5 };
  }
  if (/\b(?:entry|opening|initial)\s+cash\b/i.test(low) && !/\b(?:covenant|exit|flow|burn|sweep)\b/i.test(low)) {
    return { key: "ENTRY_CASH", priority: 5 };
  }
  if (/\b(?:sponsor\s+(?:entry\s+|cash\s+)?equity|equity\s+check|new\s+sponsor\s+equity|total\s+entry\s+equity|initial\s+equity)\b/i.test(low) && !/\bexit|proceeds|rollover\b/i.test(low)) {
    return { key: "SPONSOR_EQUITY", priority: /\bsponsor\b/i.test(low) ? 6 : 5 };
  }
  if (/\b(?:(?:management\s+)?rollover\s+equity|management\s+equity\s+rollover|equity\s+rollover)\b/i.test(low)) {
    return { key: "ROLLOVER_EQUITY", priority: 5 };
  }
  // RT117-03: Additive transaction/advisory/financing fees (higher priority for explicit "Total ... Fees" so sub-lines don't double-count!)
  if (/\b(?:total\s+)?(?:transaction|advisory|financing|deal)\s+(?:(?:&|and)\s+(?:financing|advisory|transaction)\s+)?fees?(?:\s*(?:&|and)\s*expenses?)?\b/i.test(low)) {
    const isTotalFee = /\btotal\b/i.test(low);
    return { key: "TRANSACTION_FEES", priority: isTotalFee ? 6 : 5, additive: !isTotalFee };
  }

  // Exit Valuation & Proceeds (RT117-03: distinguish Sponsor Exit Proceeds vs Total Exit Equity Value!)
  if (/\b(?:exit|terminal)\s+(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/\bmultiple|\/|margin|growth\b/i.test(low)) {
    return { key: "EXIT_EBITDA", priority: 5 };
  }
  if (/\b(?:exit|terminal)\s+(?:enterprise\s+value|\bev\b)\b/i.test(low) && !/\bmultiple|\/|ebitda\b/i.test(low)) {
    return { key: "EXIT_EV", priority: 5 };
  }
  if (/\b(?:exit|ending|terminal)\s+net\s+debt\b/i.test(low) && !/\bleverage|\/|ebitda\b/i.test(low)) {
    return { key: "EXIT_NET_DEBT", priority: 5 };
  }
  if (/\b(?:exit|ending|terminal)\s+(?:total\s+)?debt\b/i.test(low) && !/\b(?:paydown|repayment|leverage|\/|interest|service)\b/i.test(low)) {
    return { key: "EXIT_DEBT", priority: 5 };
  }
  if (/\b(?:exit|ending|terminal)\s+cash\b/i.test(low) && !/\b(?:flow|covenant|sweep)\b/i.test(low)) {
    return { key: "EXIT_CASH", priority: 5 };
  }
  if (/\b(?:exit\s+sponsor\s+(?:equity\s+)?proceeds|sponsor\s+exit\s+(?:equity\s+)?proceeds|sponsor\s+net\s+proceeds|sponsor\s+exit\s+equity)\b/i.test(low)) {
    return { key: "SPONSOR_EXIT_PROCEEDS", priority: 6 };
  }
  if (/\b(?:(?:total\s+)?exit\s+equity(?:\s+value|\s+proceeds)?|terminal\s+equity\s+value|net\s+equity\s+proceeds)\b/i.test(low)) {
    return { key: "EXIT_EQUITY", priority: 5 };
  }
  // RT117-03: Additive interim dividends / recaps (higher priority for explicit "Total/Cumulative Dividends")
  if (/\b(?:(?:total|cumulative)\s+(?:sponsor\s+)?dividends?|interim\s+dividends?|dividend\s+recap(?:italization)?|sponsor\s+dividends?)\b/i.test(low)) {
    const isTotalDiv = /\b(?:total|cumulative)\b/i.test(low);
    return { key: "INTERIM_DIVIDENDS", priority: isTotalDiv ? 6 : 5, additive: !isTotalDiv };
  }
  if (/\b(?:management\s+incentive\s+plan|\bmip\b|management\s+promote|option\s+pool\s+dilution)\b/i.test(low)) {
    return { key: "MIP_PROMOTE", priority: 5 };
  }
  // RT117-07: Separate Cumulative FCF / CFADS from Total Debt Paydown!
  if (/\b(?:cumulative\s+(?:free\s+cash\s+flow|fcf|cfads|cash\s+available\s+for\s+debt\s+service)|total\s+(?:free\s+cash\s+flow|fcf|cfads))\b/i.test(low)) {
    return { key: "CUM_FCF", priority: 5 };
  }
  if (/\b(?:total|cumulative)\s+debt\s+(?:paydown|repayment|reduction)\b/i.test(low)) {
    return { key: "TOTAL_DEBT_PAYDOWN", priority: 5 };
  }

  return null;
}

function isSectionResetHeader(low: string): boolean {
  return /\b(?:entry\s+valuation|exit\s+valuation|returns?\s+(?:summary|analysis|waterfall)|value\s+creation|debt\s+schedule|cash\s+flow|operating\s+projections|credit\s+stats|leverage\s+summary)\b/i.test(low);
}

function isSubtotalOrPercentLabel(low: string): boolean {
  return /\b(?:total|subtotal|sub-total)\b/i.test(low) || isPercentOrPerShareLabel(low) || /\b(?:multiple|margin|ratio|leverage|irr|moic)\b/i.test(low);
}

function isSourcesHeader(label: string): boolean {
  return /^\s*sources(?:\s+of\s+(?:funds|capital))?(?:\s*\([^)]*\))?\s*:?\s*$/i.test(label);
}

function isUsesHeader(label: string): boolean {
  return /^\s*uses(?:\s+of\s+(?:funds|capital))?(?:\s*\([^)]*\))?\s*:?\s*$/i.test(label);
}

function hasLboSignature(fields: Map<LboFieldKey, LboRawEntry>): boolean {
  return (
    (fields.has("TOTAL_SOURCES") && fields.has("TOTAL_USES")) ||
    (fields.has("ENTRY_EV") && fields.has("EXIT_EV")) ||
    (fields.has("SPONSOR_EQUITY") && (fields.has("EXIT_EQUITY") || fields.has("SPONSOR_EXIT_PROCEEDS"))) ||
    fields.has("REPORTED_MOIC") ||
    fields.has("REPORTED_IRR")
  );
}

function parseLboWorkbook(wb: XlsxWorkbookModel, overrideCcy?: string): ParsedLboData | null {
  interface CellSnap {
    raw: string;
    num?: number;
    inlineSuffixScaled: boolean;
    isPctFmt: boolean;
    addr: string;
    err: boolean;
  }
  interface SheetCandidate {
    name: string;
    data: ParsedLboData;
    score: number;
  }

  const candidates: SheetCandidate[] = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<number, Map<number, CellSnap>>();
    let maxRow = 0;
    let maxCol = 0;
    let euHits = 0;
    let usHits = 0;
    const bannerTexts: string[] = [sheet.name.replace(/[_-]+/g, " ")];

    for (const [addr, cell] of sheet.cells.entries()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      const isErr = cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR";
      const rv = isErr ? undefined : (cell.evaluatedValue ?? cell.cachedValue);
      const raw = rv === null || rv === undefined ? "" : String(rv);
      if (raw) {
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
        err: isErr || isErrorToken(raw),
      });
    }

    // RT117-05: Only scan genuine title/header rows (row <= 4, non-classified labels, or explicit unit banners) for scale/ccy!
    for (let r = 1; r <= Math.min(maxRow, 5); r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      for (const cell of rm.values()) {
        if (!cell.raw || cell.num !== undefined) continue;
        if (classifyLboRow(cell.raw)) continue;
        if (r <= 4 || /\(\s*[$€£¥₹]|in\s+(?:millions?|billions?|thousands?|mm|mn|bn)\b/i.test(cell.raw)) {
          bannerTexts.push(cell.raw);
        }
      }
    }

    // RT117-09: Scan up to col 8 for LBO hits so side-by-side / offset tables are never missed!
    let lboHits = 0;
    for (let r = 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm) continue;
      for (let c = 1; c <= Math.min(maxCol, 8); c++) {
        const cell = rm.get(c);
        if (cell?.raw && classifyLboRow(cell.raw)) { lboHits++; break; }
      }
    }
    if (lboHits < 2) continue;

    const banner = bannerTexts.join(" ");
    const sheetScale = detectScale(banner) ?? 1;
    const sheetCcy = (overrideCcy || detectCurrency(banner) || "USD").toUpperCase();
    const isEu = euHits > usHits && euHits >= 2;

    const fields = new Map<LboFieldKey, LboRawEntry>();
    const formulaErrors: Array<{ label: string; raw: string; ref: LboAuditRef }> = [];
    const warnings: string[] = [];
    const activeBlockByCol = new Map<number, "SOURCES" | "USES">();

    const addSubLine = (subKey: "SOURCE_SUB" | "USE_SUB", val: number, ref: LboAuditRef) => {
      const ex = fields.get(subKey);
      if (!ex) {
        fields.set(subKey, { value: val, ref, priority: 4, additive: true, sourceRefs: [ref] });
      } else if (!ex.sourceRefs.some((r) => r.sheet === ref.sheet && r.address === ref.address)) {
        ex.value += val;
        ex.sourceRefs = [...ex.sourceRefs, ref];
      }
    };

    for (let r = 1; r <= maxRow; r++) {
      const rm = grid.get(r);
      if (!rm || rm.size === 0) {
        // RT117-06: Blank separator row terminates open Sources/Uses blocks so downstream valuation rows never pollute!
        activeBlockByCol.clear();
        continue;
      }

      for (let c = 1; c <= maxCol; c++) {
        const lblCell = rm.get(c);
        if (!lblCell || !lblCell.raw.trim() || lblCell.num !== undefined) continue;
        const label = lblCell.raw.trim();
        const low = label.toLowerCase().replace(/\s+/g, " ");

        if (isSourcesHeader(label)) { activeBlockByCol.set(c, "SOURCES"); continue; }
        if (isUsesHeader(label)) { activeBlockByCol.set(c, "USES"); continue; }
        if (isSectionResetHeader(low)) { activeBlockByCol.delete(c); continue; }

        const colBlock = activeBlockByCol.get(c);
        const cls = classifyLboRow(label);

        // Determine the candidate value cells to the right of label (stopping before the next text label column!)
        const rightCells: CellSnap[] = [];
        for (let vc = c + 1; vc <= maxCol; vc++) {
          const cand = rm.get(vc);
          if (!cand) continue;
          // Stop if we hit a side-by-side label column (e.g., Col D "Uses" next to Col A-B "Sources")
          if (cand.num === undefined && !cand.err && cand.raw.trim() && !/\d/.test(cand.raw)) break;
          if (cand.num !== undefined || cand.err || (cand.raw.trim() && /\d/.test(cand.raw))) {
            rightCells.push(cand);
          }
        }
        if (rightCells.length === 0) continue;

        const key: LboFieldKey | null = cls
          ? cls.key
          : colBlock === "SOURCES" && !isSubtotalOrPercentLabel(low)
            ? "SOURCE_SUB"
            : colBlock === "USES" && !isSubtotalOrPercentLabel(low)
              ? "USE_SUB"
              : null;
        if (!key) continue;

        if (key === "TOTAL_SOURCES") activeBlockByCol.delete(c);
        if (key === "TOTAL_USES") activeBlockByCol.delete(c);

        // RT117-09: For money keys, skip `%` formatted cells (e.g. "% before $" tables); for terminal EXIT_* / CUM_FCF multi-col schedules, pick rightmost non-% cell!
        const isMoneyKey = !NON_MONEY_KEYS.has(key);
        const eligibleCells = isMoneyKey
          ? rightCells.filter((rc) => !rc.isPctFmt && !rc.raw.trim().endsWith("%"))
          : rightCells;
        if (eligibleCells.length === 0) continue;

        const valCell = TERMINAL_COL_KEYS.has(key) && eligibleCells.length > 1
          ? eligibleCells[eligibleCells.length - 1]!
          : eligibleCells[0]!;

        const ref: LboAuditRef = { sheet: sheet.name, address: valCell.addr, label };
        if (valCell.err) {
          if (cls) formulaErrors.push({ label, raw: valCell.raw || "#ERR!", ref });
          continue;
        }

        const rowScale = NON_MONEY_KEYS.has(key) ? 1 : (detectScale(label) ?? sheetScale);
        let val: number | undefined;
        let rawNumeric: number | undefined;
        let explicitPct = false;
        if (valCell.num !== undefined) {
          rawNumeric = valCell.num;
          explicitPct = valCell.isPctFmt;
          if (key === "REPORTED_IRR") {
            // RT117-04: Defer ambiguous unformatted IRR scaling until impliedIrrPct is known; convert explicit `%` immediately!
            val = valCell.isPctFmt ? valCell.num * 100 : valCell.num;
          } else {
            val = valCell.inlineSuffixScaled ? valCell.num : valCell.num * rowScale;
          }
        } else {
          const parsedTok = parseLboToken(valCell.raw, key, isEu);
          if (parsedTok) {
            rawNumeric = parsedTok.value;
            explicitPct = parsedTok.isPct;
            if (key === "REPORTED_IRR") {
              val = parsedTok.value;
            } else {
              val = parsedTok.hasInlineMult ? parsedTok.value : parsedTok.value * rowScale;
            }
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;

        // RT117-09: Reject calendar years (e.g. "Exit Year" = 2029) as holding period!
        if (key === "HOLD_YEARS" && (val >= 1900 || val <= 0 || val > 50)) {
          warnings.push(`Ignored non-duration value (${val}) on "${label}" (${ref.sheet}!${ref.address}); expected hold duration in years (0 < N <= 50).`);
          continue;
        }

        // RT117-06: Include classified non-subtotal money rows inside Sources/Uses blocks in their parent footing!
        if (
          colBlock === "SOURCES" &&
          key !== "TOTAL_SOURCES" &&
          key !== "SOURCE_SUB" &&
          isMoneyKey &&
          !isSubtotalOrPercentLabel(low)
        ) {
          addSubLine("SOURCE_SUB", val, ref);
        } else if (
          colBlock === "USES" &&
          key !== "TOTAL_USES" &&
          key !== "USE_SUB" &&
          isMoneyKey &&
          !isSubtotalOrPercentLabel(low)
        ) {
          addSubLine("USE_SUB", val, ref);
        }

        const priority = cls ? cls.priority : 4;
        const additive = cls ? Boolean(cls.additive) : key === "SOURCE_SUB" || key === "USE_SUB";
        const nextEntry: LboRawEntry = { value: val, rawNumeric, explicitPct, ref, priority, additive, sourceRefs: [ref] };
        const existing = fields.get(key);
        if (!existing) fields.set(key, nextEntry);
        else if (priority > existing.priority) fields.set(key, nextEntry);
        else if (priority === existing.priority && additive && existing.additive) {
          existing.value += nextEntry.value;
          existing.sourceRefs = [...existing.sourceRefs, ref];
        }
      }
    }

    if (!hasLboSignature(fields)) continue;
    const isSummaryName = /\blbo\b|\breturns?\b|\bsummary\b|\bbase\b|\boutput\b/i.test(sheet.name) ? 3 : 0;
    const isDownsideName = /\bdownside\b|\bstress\b|\bbear\b|\bsensitiv/i.test(sheet.name) ? -2 : 0;
    candidates.push({
      name: sheet.name,
      data: { sheetName: sheet.name, currency: sheetCcy, moneyScale: sheetScale, fields, formulaErrors, warnings },
      score: fields.size * 2 + isSummaryName + isDownsideName,
    });
  }

  if (candidates.length === 0) return null;
  candidates.sort((a, b) => b.score - a.score);
  const primary = candidates[0]!.data;
  if (candidates.length > 1) {
    primary.warnings.push(
      `Multiple LBO tabs detected (${candidates.map((c) => c.name).join(", ")}); audited primary tab "${primary.sheetName}" without cross-contaminating scenarios.`,
    );
  }
  return primary;
}

/** RT117-02: Native PDF table extractor for LBO IC Decks & Sponsor Presentation PDFs! */
function parseLboPdf(pdfDoc: PdfExtractionResult, overrideCcy?: string): ParsedLboData | null {
  if (!pdfDoc.tables || pdfDoc.tables.length === 0) return null;
  const fields = new Map<LboFieldKey, LboRawEntry>();
  const warnings: string[] = [];
  let detectedCcy = overrideCcy?.toUpperCase();
  let primaryScale = 1;
  let primaryTitle = pdfDoc.fileName || "LBO PDF";

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const tblScale = Number(tbl.bannerScale ?? 1n) || detectScale(tblBanner) || 1;
    const tblCcy = detectCurrency(tblBanner);
    if (primaryScale === 1 && tblScale > 1) primaryScale = tblScale;
    if (!detectedCcy && tblCcy) detectedCcy = tblCcy;

    let activeBlock: "SOURCES" | "USES" | null = null;
    const addSub = (subKey: "SOURCE_SUB" | "USE_SUB", val: number, ref: LboAuditRef) => {
      const ex = fields.get(subKey);
      if (!ex) fields.set(subKey, { value: val, ref, priority: 4, additive: true, sourceRefs: [ref] });
      else {
        ex.value += val;
        ex.sourceRefs = [...ex.sourceRefs, ref];
      }
    };

    for (const row of tbl.rows) {
      const label = (row.label ?? "").trim();
      const low = label.toLowerCase().replace(/\s+/g, " ");
      if (!label) { activeBlock = null; continue; }
      if (isSourcesHeader(label)) { activeBlock = "SOURCES"; continue; }
      if (isUsesHeader(label)) { activeBlock = "USES"; continue; }
      if (isSectionResetHeader(low)) { activeBlock = null; continue; }

      const cls = classifyLboRow(label);
      const key: LboFieldKey | null = cls
        ? cls.key
        : activeBlock === "SOURCES" && !isSubtotalOrPercentLabel(low)
          ? "SOURCE_SUB"
          : activeBlock === "USES" && !isSubtotalOrPercentLabel(low)
            ? "USE_SUB"
            : null;
      if (!key) continue;
      if (key === "TOTAL_SOURCES" || key === "TOTAL_USES") activeBlock = null;

      const isMoneyKey = !NON_MONEY_KEYS.has(key);
      const eligible = isMoneyKey ? row.cells.filter((c) => !c.parsed.isPercent) : row.cells;
      if (eligible.length === 0) continue;
      const cell = TERMINAL_COL_KEYS.has(key) && eligible.length > 1 ? eligible[eligible.length - 1]! : eligible[0]!;
      const ref: LboAuditRef = { sheet: `PDF p.${cell.page}`, address: `R${cell.rowIndex + 1}C${cell.colIndex + 1}`, label };

      let val: number;
      let explicitPct = cell.parsed.isPercent;
      let rawNumeric: number | undefined;
      if (NON_MONEY_KEYS.has(key)) {
        rawNumeric = Number(cell.parsed.displayedValueMicro) / 1e6;
        val = rawNumeric;
      } else {
        val = Number(cell.parsed.valueMicro) / 1e6;
        if (cell.appliedScale === 1n && tblScale > 1 && cell.scaleSource === "none") val *= tblScale;
      }
      if (!Number.isFinite(val)) continue;
      if (key === "HOLD_YEARS" && (val >= 1900 || val <= 0 || val > 50)) continue;

      if (activeBlock === "SOURCES" && key !== "TOTAL_SOURCES" && key !== "SOURCE_SUB" && isMoneyKey && !isSubtotalOrPercentLabel(low)) {
        addSub("SOURCE_SUB", val, ref);
      } else if (activeBlock === "USES" && key !== "TOTAL_USES" && key !== "USE_SUB" && isMoneyKey && !isSubtotalOrPercentLabel(low)) {
        addSub("USE_SUB", val, ref);
      }

      const priority = cls ? cls.priority : 4;
      const additive = cls ? Boolean(cls.additive) : key === "SOURCE_SUB" || key === "USE_SUB";
      const nextEntry: LboRawEntry = { value: val, rawNumeric, explicitPct, ref, priority, additive, sourceRefs: [ref] };
      const ex = fields.get(key);
      if (!ex) fields.set(key, nextEntry);
      else if (priority > ex.priority) fields.set(key, nextEntry);
      else if (priority === ex.priority && additive && ex.additive) {
        ex.value += nextEntry.value;
        ex.sourceRefs = [...ex.sourceRefs, ref];
      }
    }
    if (hasLboSignature(fields) && tbl.title) primaryTitle = tbl.title;
  }

  if (!hasLboSignature(fields)) return null;
  return {
    sheetName: primaryTitle,
    currency: (detectedCcy || "USD").toUpperCase(),
    moneyScale: primaryScale,
    fields,
    formulaErrors: [],
    warnings,
  };
}

function scoreToLboGrade(score: number): LboAuditMetrics["lboGrade"] {
  if (score >= 92) return "A+";
  if (score >= 84) return "A";
  if (score >= 74) return "B";
  if (score >= 62) return "C";
  if (score >= 48) return "D";
  return "F";
}

export function runLboReturnsAudit(
  input: LboAuditInput,
  options: LboAuditOptions = {},
): LboReturnsReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "lbo_model.xlsx";
  const evaluatedAtIso = new Date().toISOString();

  // RT117-02: Parse XLSX first, falling back to native PDF table extraction!
  const parsed =
    (input.xlsxModel ? parseLboWorkbook(input.xlsxModel, options.currency) : null) ??
    (input.pdfDoc ? parseLboPdf(input.pdfDoc, options.currency) : null);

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
        lboScore: 0,
        lboGrade: "N/A",
      },
      checks: [],
      warnings: ["No LBO Sources & Uses or Entry/Exit Returns Waterfall schedule detected."],
    };
  }

  const ccy = parsed.currency;
  const f = parsed.fields;
  const warnings: string[] = [...parsed.warnings];
  const checks: LboAuditCheck[] = [];
  let seq = 1;

  const pushCheck = (c: Omit<LboAuditCheck, "id" | "currency">) => {
    checks.push({ id: `LBO-${seq++}`, currency: ccy, ...c });
  };

  const get = (k: LboFieldKey): number | undefined => f.get(k)?.value;
  const refsOf = (...keys: LboFieldKey[]): LboAuditRef[] => keys.flatMap((k) => f.get(k)?.sourceRefs ?? []);

  for (const fe of parsed.formulaErrors) {
    pushCheck({
      kind: "LBO_EVAL_ERROR",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      title: `Formula Error in ${fe.label}`,
      detail: `Cell ${fe.ref.sheet}!${fe.ref.address} evaluates to ${fe.raw}.`,
      unit: "MONEY",
      refs: [fe.ref],
    });
  }

  // RT117-18: Tightened default tolerance (0.05% of scale, capped at $100K, min $100) — never $5M on $B!
  const defaultTol = Math.min(100_000, Math.max(100, parsed.moneyScale * 0.0005));
  const tol = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0 ? options.materiality : defaultTol;

  const totalSources = get("TOTAL_SOURCES");
  const sourceSub = get("SOURCE_SUB");
  const totalUses = get("TOTAL_USES");
  const useSub = get("USE_SUB");

  // RT117-07: Preserve raw signs on Debt, Cash, MIP & Fees — flag negative balances instead of masking via Math.abs!
  const entryEbitda = get("ENTRY_EBITDA");
  const entryMultipleX = get("ENTRY_MULTIPLE");
  const entryEv = get("ENTRY_EV");
  const entryDebt = get("ENTRY_DEBT");
  const entryCash = get("ENTRY_CASH");
  const reportedEntryNetDebt = get("ENTRY_NET_DEBT");
  const entryNetDebt = reportedEntryNetDebt ?? (entryDebt !== undefined && entryCash !== undefined ? entryDebt - entryCash : entryDebt);
  const sponsorEntryEquity = get("SPONSOR_EQUITY");
  const rolloverEquity = get("ROLLOVER_EQUITY") ?? 0;
  const totalEntryEquity = sponsorEntryEquity !== undefined ? sponsorEntryEquity + rolloverEquity : undefined;
  const rawTxFees = get("TRANSACTION_FEES");
  let txFees = 0;
  if (rawTxFees !== undefined) {
    if (rawTxFees < 0) {
      warnings.push(`Transaction Fees stored as negative (${formatLboMoney(rawTxFees, ccy)}); normalized to positive magnitude.`);
      txFees = Math.abs(rawTxFees);
    } else {
      txFees = rawTxFees;
    }
  }
  const reportedEntryLev = get("ENTRY_LEVERAGE");
  const reportedEntryNetLev = get("ENTRY_NET_LEVERAGE");

  const exitEbitda = get("EXIT_EBITDA");
  const exitMultipleX = get("EXIT_MULTIPLE");
  const exitEv = get("EXIT_EV");
  const exitDebt = get("EXIT_DEBT");
  const exitCash = get("EXIT_CASH");
  const reportedExitNetDebt = get("EXIT_NET_DEBT");
  const exitNetDebt = reportedExitNetDebt ?? (exitDebt !== undefined && exitCash !== undefined ? exitDebt - exitCash : exitDebt);
  const reportedExitLev = get("EXIT_LEVERAGE");
  const totalExitEquity = get("EXIT_EQUITY");
  const sponsorExitProceeds = get("SPONSOR_EXIT_PROCEEDS");

  // RT117-03: Sign-normalize interim dividends stored as cash outflow `(100)` with an explicit warning!
  const rawDivs = get("INTERIM_DIVIDENDS");
  let interimDividends = 0;
  if (rawDivs !== undefined) {
    if (rawDivs < 0) {
      warnings.push(`Interim Dividends stored as negative outflow (${formatLboMoney(rawDivs, ccy)}); normalized to positive sponsor receipt.`);
      interimDividends = Math.abs(rawDivs);
    } else {
      interimDividends = rawDivs;
    }
  }

  const rawMip = get("MIP_PROMOTE");
  let mipPromote = 0;
  if (rawMip !== undefined) {
    if (rawMip < 0) {
      pushCheck({
        kind: "LBO_EXIT_VALUATION",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        title: "Negative MIP / Management Promote Balance",
        detail: `MIP / Promote reported as ${formatLboMoney(rawMip, ccy)}; expected non-negative dilution amount.`,
        expectedValue: 0,
        actualValue: rawMip,
        variance: rawMip,
        unit: "MONEY",
        refs: refsOf("MIP_PROMOTE"),
      });
      mipPromote = Math.abs(rawMip);
    } else {
      mipPromote = rawMip;
    }
  }

  const cumFcf = get("CUM_FCF");
  const totalDebtPaydown = get("TOTAL_DEBT_PAYDOWN");
  const holdYears = options.holdYears !== undefined && Number.isFinite(options.holdYears) && options.holdYears > 0 ? options.holdYears : get("HOLD_YEARS");
  const reportedMoic = get("REPORTED_MOIC");

  // RT117-07: Flag negative debt or cash balances explicitly (e.g., broken debt sweep overdraft)
  if (entryDebt !== undefined && entryDebt < -tol) {
    pushCheck({
      kind: "LBO_ENTRY_VALUATION",
      status: "FAIL",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      title: "Negative Entry Total Debt Balance",
      detail: `Entry Total Debt is negative (${formatLboMoney(entryDebt, ccy)}); debt principal cannot be negative.`,
      expectedValue: 0,
      actualValue: entryDebt,
      variance: entryDebt,
      unit: "MONEY",
      refs: refsOf("ENTRY_DEBT"),
    });
  }
  if (exitDebt !== undefined && exitDebt < -tol) {
    pushCheck({
      kind: "LBO_EXIT_VALUATION",
      status: "FAIL",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      title: "Negative Exit Total Debt Balance (Broken Cash Sweep)",
      detail: `Exit Total Debt is negative (${formatLboMoney(exitDebt, ccy)}), indicating an uncapped cash sweep over-paying debt below $0.`,
      expectedValue: 0,
      actualValue: exitDebt,
      variance: exitDebt,
      unit: "MONEY",
      refs: refsOf("EXIT_DEBT"),
    });
  }
  if (exitCash !== undefined && exitCash < -tol) {
    pushCheck({
      kind: "LBO_EXIT_VALUATION",
      status: "FAIL",
      severity: "HIGH",
      sheetName: parsed.sheetName,
      title: "Negative Exit Cash Balance",
      detail: `Exit Cash is negative (${formatLboMoney(exitCash, ccy)}), indicating an unfunded liquidity deficit.`,
      expectedValue: 0,
      actualValue: exitCash,
      variance: exitCash,
      unit: "MONEY",
      refs: refsOf("EXIT_CASH"),
    });
  }

  // 1. Sources === Uses Balance & Sub-Line Footing (RT117-19: check even when sourceSub/useSub <= 0!)
  if (totalSources !== undefined && totalUses !== undefined) {
    const diff = totalSources - totalUses;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_SOURCES_USES_BALANCE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      title: "LBO Sources & Uses Balance",
      detail: `Total Sources (${formatLboMoney(totalSources, ccy)}) vs Total Uses (${formatLboMoney(totalUses, ccy)}); variance ${formatLboMoney(diff, ccy)}.`,
      expectedValue: totalUses,
      actualValue: totalSources,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("TOTAL_SOURCES", "TOTAL_USES"),
    });
  }
  if (totalSources !== undefined && sourceSub !== undefined) {
    const diff = totalSources - sourceSub;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_SOURCES_USES_BALANCE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      title: "Sources of Funds Footing",
      detail: `Total Sources (${formatLboMoney(totalSources, ccy)}) vs Sum of Source Lines (${formatLboMoney(sourceSub, ccy)}).`,
      expectedValue: sourceSub,
      actualValue: totalSources,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("TOTAL_SOURCES", "SOURCE_SUB"),
    });
  }
  if (totalUses !== undefined && useSub !== undefined) {
    const diff = totalUses - useSub;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_SOURCES_USES_BALANCE",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      title: "Uses of Funds Footing",
      detail: `Total Uses (${formatLboMoney(totalUses, ccy)}) vs Sum of Use Lines (${formatLboMoney(useSub, ccy)}).`,
      expectedValue: useSub,
      actualValue: totalUses,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("TOTAL_USES", "USE_SUB"),
    });
  }

  // 2. Entry Valuation Proof: Entry EV === Entry EBITDA × Entry Multiple, Entry Net Debt Proof, & Entry Equity Check Proof
  if (entryEv !== undefined && entryEbitda !== undefined && entryMultipleX !== undefined) {
    const expectedEv = entryEbitda * entryMultipleX;
    const diff = entryEv - expectedEv;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_ENTRY_VALUATION",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      title: "Entry Enterprise Value Proof (EBITDA × Multiple)",
      detail: `Entry EBITDA (${formatLboMoney(entryEbitda, ccy)}) × ${entryMultipleX.toFixed(2)}× = ${formatLboMoney(expectedEv, ccy)} vs Reported Entry EV ${formatLboMoney(entryEv, ccy)}.`,
      expectedValue: expectedEv,
      actualValue: entryEv,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("ENTRY_EBITDA", "ENTRY_MULTIPLE", "ENTRY_EV"),
    });
  }

  // RT117-07: Entry Net Debt Component Reconciliation (`Entry Debt − Entry Cash === Entry Net Debt`)
  if (reportedEntryNetDebt !== undefined && entryDebt !== undefined && entryCash !== undefined) {
    const expectedNd = entryDebt - entryCash;
    const diff = reportedEntryNetDebt - expectedNd;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_ENTRY_VALUATION",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      title: "Entry Net Debt Reconciliation (Entry Debt − Entry Cash)",
      detail: `Entry Debt (${formatLboMoney(entryDebt, ccy)}) − Entry Cash (${formatLboMoney(entryCash, ccy)}) = ${formatLboMoney(expectedNd, ccy)} vs Reported Entry Net Debt ${formatLboMoney(reportedEntryNetDebt, ccy)}.`,
      expectedValue: expectedNd,
      actualValue: reportedEntryNetDebt,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("ENTRY_DEBT", "ENTRY_CASH", "ENTRY_NET_DEBT"),
    });
  }

  // RT117-01 + RT117-07: Entry Capitalization / Equity Check Proof (`Entry Net Debt + Total Entry Equity === Entry EV + Tx Fees`)
  let feesFundedByDealCapital = false;
  if (entryEv !== undefined && entryNetDebt !== undefined && totalEntryEquity !== undefined) {
    const capTotal = entryNetDebt + totalEntryEquity;
    const targetWithFees = entryEv + txFees;
    if (txFees > 0 && Math.abs(capTotal - targetWithFees) <= tol) {
      feesFundedByDealCapital = true;
    }
    const expectedCap = feesFundedByDealCapital ? targetWithFees : entryEv;
    const diff = capTotal - expectedCap;
    const ok = Math.abs(diff) <= tol;
    if (ok || (totalSources === undefined && totalUses === undefined) || Math.abs(diff) > tol) {
      pushCheck({
        kind: "LBO_ENTRY_VALUATION",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: parsed.sheetName,
        title: "Entry Capitalization / Equity Check Proof",
        detail: `Entry Net Debt (${formatLboMoney(entryNetDebt, ccy)}) + Total Entry Equity (${formatLboMoney(totalEntryEquity, ccy)}) = ${formatLboMoney(capTotal, ccy)} vs Entry EV${feesFundedByDealCapital ? ` + Fees (${formatLboMoney(txFees, ccy)})` : ""} (${formatLboMoney(expectedCap, ccy)}).`,
        expectedValue: expectedCap,
        actualValue: capTotal,
        variance: diff,
        unit: "MONEY",
        refs: refsOf("ENTRY_EV", "ENTRY_NET_DEBT", "SPONSOR_EQUITY", "ROLLOVER_EQUITY", "TRANSACTION_FEES"),
      });
    }
  }

  // 3. Entry Leverage Proofs (Gross & Net!) & Credit Committee Leverage Guardrail
  let entryLeverageX: number | undefined;
  let entryNetLeverageX: number | undefined;
  if (entryEbitda !== undefined && entryEbitda <= 0 && entryDebt !== undefined && entryDebt > tol) {
    // RT117-07: Distressed negative/zero EBITDA carrying LBO debt!
    pushCheck({
      kind: "LBO_LEVERAGE_DEBT_CAPACITY",
      status: "FAIL",
      severity: "CRITICAL",
      sheetName: parsed.sheetName,
      title: "Non-Positive Entry EBITDA with Leverage (Unsustainable Debt Load)",
      detail: `Entry EBITDA is ${formatLboMoney(entryEbitda, ccy)} with ${formatLboMoney(entryDebt, ccy)} of Entry Debt — Debt/EBITDA is non-meaningful / distressed.`,
      expectedValue: 0,
      actualValue: entryEbitda,
      variance: entryEbitda,
      unit: "MONEY",
      refs: refsOf("ENTRY_EBITDA", "ENTRY_DEBT"),
    });
  } else if (entryEbitda !== undefined && entryEbitda > 0 && entryDebt !== undefined && entryDebt >= 0) {
    entryLeverageX = entryDebt / entryEbitda;
    if (entryNetDebt !== undefined) entryNetLeverageX = entryNetDebt / entryEbitda;
    if (reportedEntryLev !== undefined) {
      const diff = reportedEntryLev - entryLeverageX;
      const ok = Math.abs(diff) <= 0.1;
      pushCheck({
        kind: "LBO_LEVERAGE_DEBT_CAPACITY",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: parsed.sheetName,
        title: "Entry Gross Leverage Reconciliation (Debt ÷ Entry EBITDA)",
        detail: `Implied Entry Gross Leverage ${entryLeverageX.toFixed(2)}× (${formatLboMoney(entryDebt, ccy)} ÷ ${formatLboMoney(entryEbitda, ccy)}) vs Reported ${reportedEntryLev.toFixed(2)}×.`,
        expectedValue: entryLeverageX,
        actualValue: reportedEntryLev,
        variance: diff,
        unit: "MULTIPLE",
        refs: refsOf("ENTRY_DEBT", "ENTRY_EBITDA", "ENTRY_LEVERAGE"),
      });
    }
    if (reportedEntryNetLev !== undefined && entryNetLeverageX !== undefined) {
      const diff = reportedEntryNetLev - entryNetLeverageX;
      const ok = Math.abs(diff) <= 0.1;
      pushCheck({
        kind: "LBO_LEVERAGE_DEBT_CAPACITY",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: parsed.sheetName,
        title: "Entry Net Leverage Reconciliation (Net Debt ÷ Entry EBITDA)",
        detail: `Implied Entry Net Leverage ${entryNetLeverageX.toFixed(2)}× (${formatLboMoney(entryNetDebt!, ccy)} ÷ ${formatLboMoney(entryEbitda, ccy)}) vs Reported ${reportedEntryNetLev.toFixed(2)}×.`,
        expectedValue: entryNetLeverageX,
        actualValue: reportedEntryNetLev,
        variance: diff,
        unit: "MULTIPLE",
        refs: refsOf("ENTRY_NET_DEBT", "ENTRY_EBITDA", "ENTRY_NET_LEVERAGE"),
      });
    }
    const levStatus: LboAuditCheck["status"] = entryLeverageX > 7.5 ? "FAIL" : entryLeverageX > 6.0 ? "WARNING" : "PASS";
    pushCheck({
      kind: "LBO_LEVERAGE_DEBT_CAPACITY",
      status: levStatus,
      severity: levStatus === "FAIL" ? "HIGH" : levStatus === "WARNING" ? "MEDIUM" : "INFO",
      sheetName: parsed.sheetName,
      title: "Entry Debt Capacity / Leverage Guardrail",
      detail: `Opening leverage of ${entryLeverageX.toFixed(2)}× EBITDA (Watch > 6.0×, Aggressive > 7.5×).`,
      expectedValue: 6.0,
      actualValue: entryLeverageX,
      variance: entryLeverageX - 6.0,
      unit: "MULTIPLE",
      refs: refsOf("ENTRY_DEBT", "ENTRY_EBITDA"),
    });
  }

  // 4. Exit Valuation Proofs: Exit EV, Exit Net Debt, Exit Leverage & Exit Equity Waterfall
  if (exitEv !== undefined && exitEbitda !== undefined && exitMultipleX !== undefined) {
    const expectedExitEv = exitEbitda * exitMultipleX;
    const diff = exitEv - expectedExitEv;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_EXIT_VALUATION",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      title: "Exit Enterprise Value Proof (Exit EBITDA × Exit Multiple)",
      detail: `Exit EBITDA (${formatLboMoney(exitEbitda, ccy)}) × ${exitMultipleX.toFixed(2)}× = ${formatLboMoney(expectedExitEv, ccy)} vs Reported Exit EV ${formatLboMoney(exitEv, ccy)}.`,
      expectedValue: expectedExitEv,
      actualValue: exitEv,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("EXIT_EBITDA", "EXIT_MULTIPLE", "EXIT_EV"),
    });
  }

  // RT117-07: Exit Net Debt Component Reconciliation (`Exit Debt − Exit Cash === Exit Net Debt`)
  if (reportedExitNetDebt !== undefined && exitDebt !== undefined && exitCash !== undefined) {
    const expectedExitNd = exitDebt - exitCash;
    const diff = reportedExitNetDebt - expectedExitNd;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_EXIT_VALUATION",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      title: "Exit Net Debt Reconciliation (Exit Debt − Exit Cash)",
      detail: `Exit Debt (${formatLboMoney(exitDebt, ccy)}) − Exit Cash (${formatLboMoney(exitCash, ccy)}) = ${formatLboMoney(expectedExitNd, ccy)} vs Reported Exit Net Debt ${formatLboMoney(reportedExitNetDebt, ccy)}.`,
      expectedValue: expectedExitNd,
      actualValue: reportedExitNetDebt,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("EXIT_DEBT", "EXIT_CASH", "EXIT_NET_DEBT"),
    });
  }

  let exitLeverageX: number | undefined;
  if (exitEbitda !== undefined && exitEbitda > 0 && exitNetDebt !== undefined) {
    exitLeverageX = exitNetDebt / exitEbitda;
    if (reportedExitLev !== undefined) {
      const grossExitLev = exitDebt !== undefined ? exitDebt / exitEbitda : exitLeverageX;
      const expectedLev = Math.abs(reportedExitLev - exitLeverageX) <= Math.abs(reportedExitLev - grossExitLev) ? exitLeverageX : grossExitLev;
      const diff = reportedExitLev - expectedLev;
      const ok = Math.abs(diff) <= 0.1;
      pushCheck({
        kind: "LBO_DEBT_PAYDOWN_DELEVERAGING",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "HIGH",
        sheetName: parsed.sheetName,
        title: "Exit Leverage Reconciliation",
        detail: `Implied Exit Leverage ${expectedLev.toFixed(2)}× vs Reported ${reportedExitLev.toFixed(2)}×.`,
        expectedValue: expectedLev,
        actualValue: reportedExitLev,
        variance: diff,
        unit: "MULTIPLE",
        refs: refsOf("EXIT_NET_DEBT", "EXIT_DEBT", "EXIT_EBITDA", "EXIT_LEVERAGE"),
      });
    }
  }

  const sponsorOwnershipShare =
    sponsorEntryEquity !== undefined && totalEntryEquity !== undefined && totalEntryEquity > 0 && rolloverEquity > 0
      ? sponsorEntryEquity / totalEntryEquity
      : 1;

  if (totalExitEquity !== undefined && exitEv !== undefined && exitNetDebt !== undefined) {
    const expectedExitEq = exitEv - exitNetDebt - mipPromote;
    const diff = totalExitEquity - expectedExitEq;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_EXIT_VALUATION",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      title: "Exit Equity Value Waterfall Proof (Exit EV − Net Debt)",
      detail: `Exit EV (${formatLboMoney(exitEv, ccy)}) − Exit Net Debt (${formatLboMoney(exitNetDebt, ccy)})${mipPromote > 0 ? ` − MIP (${formatLboMoney(mipPromote, ccy)})` : ""} = ${formatLboMoney(expectedExitEq, ccy)} vs Reported Exit Equity ${formatLboMoney(totalExitEquity, ccy)}.`,
      expectedValue: expectedExitEq,
      actualValue: totalExitEquity,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("EXIT_EV", "EXIT_NET_DEBT", "EXIT_DEBT", "EXIT_CASH", "MIP_PROMOTE", "EXIT_EQUITY"),
    });
  }

  // RT117-03: Separate Sponsor Exit Proceeds check when Rollover Equity exists!
  if (sponsorExitProceeds !== undefined && exitEv !== undefined && exitNetDebt !== undefined) {
    const totalExpectedExitEq = exitEv - exitNetDebt - mipPromote;
    const expectedSponsorProceeds = totalExpectedExitEq * sponsorOwnershipShare;
    const diff = sponsorExitProceeds - expectedSponsorProceeds;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_EXIT_VALUATION",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      title: "Sponsor Exit Proceeds Waterfall Proof",
      detail: `Total Exit Equity (${formatLboMoney(totalExpectedExitEq, ccy)}) × Sponsor Share (${(sponsorOwnershipShare * 100).toFixed(1)}%) = ${formatLboMoney(expectedSponsorProceeds, ccy)} vs Reported Sponsor Proceeds ${formatLboMoney(sponsorExitProceeds, ccy)}.`,
      expectedValue: expectedSponsorProceeds,
      actualValue: sponsorExitProceeds,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("EXIT_EV", "EXIT_NET_DEBT", "SPONSOR_EQUITY", "ROLLOVER_EQUITY", "SPONSOR_EXIT_PROCEEDS"),
    });
  }

  // 5. MOIC Proof (RT117-03: Use Sponsor Proceeds ÷ Sponsor Equity when Sponsor Proceeds is reported; else Total Exit Equity ÷ Total Entry Equity!)
  let impliedMoic: number | undefined;
  const useSponsorOnlyMoic = sponsorExitProceeds !== undefined && sponsorEntryEquity !== undefined && sponsorEntryEquity > 0;
  const moicNumeratorExit = useSponsorOnlyMoic ? sponsorExitProceeds! : totalExitEquity;
  const moicDenomEntry = useSponsorOnlyMoic ? sponsorEntryEquity! : (totalEntryEquity ?? sponsorEntryEquity);
  if (moicDenomEntry !== undefined && moicDenomEntry > 0 && moicNumeratorExit !== undefined) {
    impliedMoic = (moicNumeratorExit + interimDividends) / moicDenomEntry;
    if (reportedMoic !== undefined) {
      const diff = reportedMoic - impliedMoic;
      const ok = Math.abs(diff) <= 0.05;
      pushCheck({
        kind: "LBO_MOIC_PROOF",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "INFO" : "CRITICAL",
        sheetName: parsed.sheetName,
        title: "Sponsor MOIC Reconciliation",
        detail: `Implied MOIC = (${formatLboMoney(moicNumeratorExit, ccy)}${interimDividends > 0 ? ` + ${formatLboMoney(interimDividends, ccy)} Divs` : ""}) ÷ ${formatLboMoney(moicDenomEntry, ccy)} = ${impliedMoic.toFixed(2)}× vs Reported ${reportedMoic.toFixed(2)}×.`,
        expectedValue: impliedMoic,
        actualValue: reportedMoic,
        variance: diff,
        unit: "MULTIPLE",
        refs: refsOf("EXIT_EQUITY", "SPONSOR_EXIT_PROCEEDS", "INTERIM_DIVIDENDS", "SPONSOR_EQUITY", "ROLLOVER_EQUITY", "REPORTED_MOIC"),
      });
    }
  }

  // 6. IRR Proof (MOIC^(1/N) - 1) — RT117-04 + RT117-08: handle 0x wipeout = -100%, finite guard, context-aware unformatted decimal IRR, proportional dividend tolerance!
  let impliedIrrPct: number | undefined;
  const moicForIrr = impliedMoic ?? reportedMoic;
  if (moicForIrr !== undefined && holdYears !== undefined && holdYears > 0) {
    if (moicForIrr <= 0) {
      impliedIrrPct = -100;
    } else {
      const rawIrr = (Math.pow(moicForIrr, 1 / holdYears) - 1) * 100;
      if (Number.isFinite(rawIrr)) {
        impliedIrrPct = rawIrr;
      } else {
        warnings.push(`Implied IRR overflowed for MOIC ${moicForIrr.toFixed(2)}× over ${holdYears} years; skipped IRR reconciliation.`);
      }
    }
  }

  // Resolve REPORTED_IRR decimal vs percentage without a blind 3.0 cliff (RT117-04)!
  let reportedIrrPct: number | undefined;
  const irrEntry = f.get("REPORTED_IRR");
  if (irrEntry) {
    if (irrEntry.explicitPct) {
      reportedIrrPct = irrEntry.value;
    } else {
      const raw = irrEntry.value;
      if (impliedIrrPct !== undefined && Math.abs(raw) <= 3.0) {
        const asPct = raw;
        const asDec = raw * 100;
        reportedIrrPct = Math.abs(asDec - impliedIrrPct) < Math.abs(asPct - impliedIrrPct) ? asDec : asPct;
      } else if (Math.abs(raw) < 1.0 && raw !== 0) {
        reportedIrrPct = raw * 100;
        warnings.push(`Unformatted IRR cell (${irrEntry.ref.sheet}!${irrEntry.ref.address} = ${raw}) interpreted as decimal (${reportedIrrPct.toFixed(2)}%); format cell as % to remove ambiguity.`);
      } else {
        reportedIrrPct = raw;
      }
    }
  }

  if (impliedIrrPct !== undefined && reportedIrrPct !== undefined && holdYears !== undefined) {
    const diff = reportedIrrPct - impliedIrrPct;
    const divRatio = moicDenomEntry && moicDenomEntry > 0 ? interimDividends / moicDenomEntry : 0;
    const irrTol = interimDividends > 0 ? 0.35 + Math.min(3.5, divRatio * 6.0) : 0.35;
    const ok = Math.abs(diff) <= irrTol;
    pushCheck({
      kind: "LBO_IRR_PROOF",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "CRITICAL",
      sheetName: parsed.sheetName,
      title: `Sponsor IRR Reconciliation (${holdYears.toFixed(1)}-Year Hold)`,
      detail: `Implied IRR (${moicForIrr !== undefined && moicForIrr <= 0 ? "0.00× wipeout" : `${moicForIrr!.toFixed(2)}×^(1/${holdYears.toFixed(1)}) − 1`}) = ${impliedIrrPct.toFixed(2)}% vs Reported IRR ${reportedIrrPct.toFixed(2)}% (var ${diff >= 0 ? "+" : ""}${diff.toFixed(2)} pp${interimDividends > 0 ? `; tol ±${irrTol.toFixed(2)} pp` : ""}).`,
      expectedValue: impliedIrrPct,
      actualValue: reportedIrrPct,
      variance: diff,
      unit: "PCT",
      refs: refsOf("REPORTED_IRR", "REPORTED_MOIC", "HOLD_YEARS", "SPONSOR_EQUITY", "EXIT_EQUITY", "SPONSOR_EXIT_PROCEEDS"),
    });
  }

  // 7. PE Value Creation Attribution Bridge: EBITDA Growth + Multiple Expansion + Deleveraging + Fees Drag === Total Equity Gain (RT117-01: ZERO plug-shopping!)
  let bridge: LboValueCreationBridge | undefined;
  const bridgeEntryEq = totalEntryEquity ?? sponsorEntryEquity;
  const bridgeExitEq = totalExitEquity ?? (sponsorExitProceeds !== undefined && sponsorOwnershipShare > 0 ? sponsorExitProceeds / sponsorOwnershipShare : undefined);
  if (
    entryEbitda !== undefined &&
    exitEbitda !== undefined &&
    entryMultipleX !== undefined &&
    exitMultipleX !== undefined &&
    entryNetDebt !== undefined &&
    exitNetDebt !== undefined &&
    bridgeEntryEq !== undefined &&
    bridgeExitEq !== undefined
  ) {
    const ebitdaGrowthValue = (exitEbitda - entryEbitda) * entryMultipleX;
    const multipleExpansionValue = exitEbitda * (exitMultipleX - entryMultipleX);
    const deleveragingAndCashValue = entryNetDebt - exitNetDebt + interimDividends - mipPromote;
    const transactionFeesDragValue = feesFundedByDealCapital ? -txFees : 0;
    const impliedTotalGain = ebitdaGrowthValue + multipleExpansionValue + deleveragingAndCashValue + transactionFeesDragValue;
    const totalEquityGain = bridgeExitEq + interimDividends - bridgeEntryEq;
    const unexplainedPlug = totalEquityGain - impliedTotalGain;

    bridge = {
      entryEquity: bridgeEntryEq,
      exitEquity: bridgeExitEq + interimDividends,
      totalEquityGain,
      ebitdaGrowthValue,
      multipleExpansionValue,
      deleveragingAndCashValue,
      transactionFeesDragValue,
      impliedTotalGain,
      unexplainedPlug,
      ebitdaGrowthSharePct: totalEquityGain > 0 ? (ebitdaGrowthValue / totalEquityGain) * 100 : undefined,
      multipleExpansionSharePct: totalEquityGain > 0 ? (multipleExpansionValue / totalEquityGain) * 100 : undefined,
      deleveragingSharePct: totalEquityGain > 0 ? (deleveragingAndCashValue / totalEquityGain) * 100 : undefined,
      transactionFeesSharePct: totalEquityGain > 0 && transactionFeesDragValue !== 0 ? (transactionFeesDragValue / totalEquityGain) * 100 : undefined,
    };

    const bridgeOk = Math.abs(unexplainedPlug) <= tol;
    pushCheck({
      kind: "LBO_VALUE_CREATION_BRIDGE",
      status: bridgeOk ? "PASS" : "FAIL",
      severity: bridgeOk ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      title: "PE Value Creation Attribution Bridge Proof",
      detail: `EBITDA Growth (${formatLboMoney(ebitdaGrowthValue, ccy)}) + Multiple Expansion (${formatLboMoney(multipleExpansionValue, ccy)}) + Deleveraging (${formatLboMoney(deleveragingAndCashValue, ccy)})${transactionFeesDragValue !== 0 ? ` + Fees Drag (${formatLboMoney(transactionFeesDragValue, ccy)})` : ""} = ${formatLboMoney(impliedTotalGain, ccy)} vs Total Equity Gain ${formatLboMoney(totalEquityGain, ccy)} (plug ${formatLboMoney(unexplainedPlug, ccy)}).`,
      expectedValue: impliedTotalGain,
      actualValue: totalEquityGain,
      variance: unexplainedPlug,
      unit: "MONEY",
      refs: refsOf("ENTRY_EBITDA", "EXIT_EBITDA", "ENTRY_MULTIPLE", "EXIT_MULTIPLE", "ENTRY_NET_DEBT", "EXIT_NET_DEBT", "SPONSOR_EQUITY", "ROLLOVER_EQUITY", "EXIT_EQUITY", "TRANSACTION_FEES"),
    });

    if (bridge.multipleExpansionSharePct !== undefined && bridge.multipleExpansionSharePct > 50) {
      pushCheck({
        kind: "LBO_VALUE_CREATION_BRIDGE",
        status: "WARNING",
        severity: "MEDIUM",
        sheetName: parsed.sheetName,
        title: "Multiple-Expansion Reliance Warning (>50% of Equity Returns)",
        detail: `Multiple expansion (${entryMultipleX.toFixed(1)}× → ${exitMultipleX.toFixed(1)}×) drives ${bridge.multipleExpansionSharePct.toFixed(1)}% of total equity value creation — high exit-market sensitivity.`,
        expectedValue: 50.0,
        actualValue: bridge.multipleExpansionSharePct,
        variance: bridge.multipleExpansionSharePct - 50.0,
        unit: "PCT",
        refs: refsOf("ENTRY_MULTIPLE", "EXIT_MULTIPLE"),
      });
    }
  }

  // 8. Debt Paydown vs Cumulative FCF Proof (RT117-07: separate Cumulative FCF vs Total Debt Paydown!)
  if (entryNetDebt !== undefined && exitNetDebt !== undefined && cumFcf !== undefined) {
    const netDebtReductionPlusDivs = entryNetDebt - exitNetDebt + interimDividends;
    const diff = netDebtReductionPlusDivs - cumFcf;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_DEBT_PAYDOWN_DELEVERAGING",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      title: "Cumulative Cash Flow vs Net Debt Paydown Proof",
      detail: `Net Debt Reduction${interimDividends > 0 ? " + Dividends" : ""} (${formatLboMoney(netDebtReductionPlusDivs, ccy)}) vs Cumulative FCF / CFADS (${formatLboMoney(cumFcf, ccy)}); variance ${formatLboMoney(diff, ccy)}.`,
      expectedValue: cumFcf,
      actualValue: netDebtReductionPlusDivs,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("ENTRY_NET_DEBT", "EXIT_NET_DEBT", "CUM_FCF", "INTERIM_DIVIDENDS"),
    });
  }
  if (entryNetDebt !== undefined && exitNetDebt !== undefined && totalDebtPaydown !== undefined) {
    const netDebtReduction = entryNetDebt - exitNetDebt;
    const grossDebtReduction = entryDebt !== undefined && exitDebt !== undefined ? entryDebt - exitDebt : netDebtReduction;
    const expectedPaydown = Math.abs(totalDebtPaydown - netDebtReduction) <= Math.abs(totalDebtPaydown - grossDebtReduction) ? netDebtReduction : grossDebtReduction;
    const diff = totalDebtPaydown - expectedPaydown;
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "LBO_DEBT_PAYDOWN_DELEVERAGING",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "INFO" : "HIGH",
      sheetName: parsed.sheetName,
      title: "Total Debt Paydown Reconciliation",
      detail: `Reported Total Debt Paydown (${formatLboMoney(totalDebtPaydown, ccy)}) vs Observed Debt Reduction (${formatLboMoney(expectedPaydown, ccy)}); variance ${formatLboMoney(diff, ccy)}.`,
      expectedValue: expectedPaydown,
      actualValue: totalDebtPaydown,
      variance: diff,
      unit: "MONEY",
      refs: refsOf("ENTRY_DEBT", "EXIT_DEBT", "ENTRY_NET_DEBT", "EXIT_NET_DEBT", "TOTAL_DEBT_PAYDOWN"),
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: LboReturnsReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let penalty = 0;
  for (const c of checks) {
    if (c.status === "FAIL") penalty += c.severity === "CRITICAL" ? 22 : 14;
    else if (c.status === "WARNING") penalty += 7;
  }
  const lboScore = checks.length === 0 ? 0 : Math.max(0, Math.round(100 - penalty));

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency: ccy,
      holdYears,
      totalSources,
      totalUses,
      entryEbitda,
      entryMultipleX,
      entryEv,
      entryDebt,
      entryCash,
      entryNetDebt,
      sponsorEntryEquity,
      rolloverEquity: rolloverEquity !== 0 ? rolloverEquity : undefined,
      totalEntryEquity,
      transactionFees: txFees > 0 ? txFees : undefined,
      entryLeverageX,
      entryNetLeverageX,
      exitEbitda,
      exitMultipleX,
      exitEv,
      exitDebt,
      exitCash,
      exitNetDebt,
      exitLeverageX,
      exitEquity: totalExitEquity,
      sponsorExitProceeds,
      interimDividends: interimDividends > 0 ? interimDividends : undefined,
      mipPromote: mipPromote > 0 ? mipPromote : undefined,
      cumulativeFcf: cumFcf,
      reportedMoic,
      impliedMoic,
      reportedIrrPct,
      impliedIrrPct,
      lboScore,
      lboGrade: checks.length === 0 ? "N/A" : scoreToLboGrade(lboScore),
    },
    bridge,
    checks,
    warnings,
  };
}

export function renderLboReturnsMarkdown(
  report: LboReturnsReport,
  engagement?: EngagementMetadata,
): string {
  // RT117-14: Strip C0/C1/ANSI/OSC/bidi overrides & escape `[` `]` against Markdown link/image exfiltration!
  const escMd = (v: unknown): string =>
    String(v ?? "")
      .replace(/\x1b\[[0-9;?]*[A-Za-z]|\x1b\][^\x07\x1b]*(?:\x07|\x1b\\)/g, "")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF]/g, "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/`/g, "\\`")
      .replace(/\[/g, "\\[")
      .replace(/\]/g, "\\]")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .trim();

  const m = report.metrics;
  const safeCcy = escMd(m.currency || "USD");
  const fmtFin = (v: number | undefined, d: number, suffix: string) =>
    v !== undefined && Number.isFinite(v) ? `${v.toFixed(d)}${suffix}` : "—";
  const fmt = (v: number | undefined, u: LboAuditCheck["unit"], c: string, isVar = false) => {
    if (v === undefined || !Number.isFinite(v)) return "—";
    const sgn = isVar && v > 0 ? "+" : "";
    if (u === "PCT") return isVar ? `${sgn}${v.toFixed(2)} pp` : `${v.toFixed(2)}%`;
    if (u === "MULTIPLE") return `${sgn}${v.toFixed(2)}×`;
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    return `${sgn}${formatLboMoney(v, c)}`;
  };

  const lines: string[] = [
    "# Crossfoot Institutional LBO Returns & PE Value Creation Attribution Audit Memo",
    "",
    `- **Deal / Target:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period / Scope:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **LBO Audit Score:** **${m.lboScore}/100 (Grade ${m.lboGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    `- **Returns Summary:** MOIC ${fmtFin(m.impliedMoic, 2, "×")} (Reported: ${fmtFin(m.reportedMoic, 2, "×")}) · IRR ${fmtFin(m.impliedIrrPct, 2, "%")} (Reported: ${fmtFin(m.reportedIrrPct, 2, "%")}) · Entry Leverage ${fmtFin(m.entryLeverageX, 2, "×")}${m.exitLeverageX !== undefined && Number.isFinite(m.exitLeverageX) ? ` · Exit Leverage ${m.exitLeverageX.toFixed(2)}×` : ""}`,
  );
  if (report.bridge) {
    const b = report.bridge;
    lines.push(
      `- **PE Value Creation Bridge:** EBITDA Growth ${escMd(formatLboMoney(b.ebitdaGrowthValue, safeCcy))} (${fmtFin(b.ebitdaGrowthSharePct, 1, "%")}) · Multiple Expansion ${escMd(formatLboMoney(b.multipleExpansionValue, safeCcy))} (${fmtFin(b.multipleExpansionSharePct, 1, "%")}) · Deleveraging ${escMd(formatLboMoney(b.deleveragingAndCashValue, safeCcy))} (${fmtFin(b.deleveragingSharePct, 1, "%")})${b.transactionFeesDragValue !== 0 ? ` · Tx Fees Drag ${escMd(formatLboMoney(b.transactionFeesDragValue, safeCcy))} (${fmtFin(b.transactionFeesSharePct, 1, "%")})` : ""}`,
    );
  }
  lines.push(
    "",
    "## LBO Model & Returns Verification Checks",
    "| ID | Check | Expected | Actual | Variance | Status | Detail |",
    "| --- | --- | ---: | ---: | ---: | :---: | --- |",
  );
  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.title)} | ${escMd(fmt(c.expectedValue, c.unit, c.currency || safeCcy, false))} | ${escMd(fmt(c.actualValue, c.unit, c.currency || safeCcy, false))} | ${escMd(fmt(c.variance, c.unit, c.currency || safeCcy, true))} | **${c.status}** | ${escMd(c.detail)} |`,
    );
  }
  return lines.join("\n");
}
