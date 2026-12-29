/**
 * Crossfoot v5.5.0 — Institutional ASC 350-40 / ASC 985-20 / IAS 38 Internal-Use Software Capitalization
 * & ASC 340-40 / IFRS 15.91 Capitalized Contract Acquisition Costs (Deferred Sales Commissions) Audit Engine!
 *
 * Hardened against Round 45 Independent Staff Red-Team (`RT45-01` .. `RT45-15`):
 *  - RT45-01: Smart impairment bucket reconciliation (direct Gross write-down under ASC 350-40/360-10-35-20 vs
 *             Accumulated Amortization & Impairment under IAS 38 vs separate allowance — ZERO double-subtraction!)
 *  - RT45-02 & RT45-04: Full SEC 10-K / SaaS S-1 / ASU 2018-15 Cloud Computing / ASC 340-40 label matrix with strict
 *             exclusions for cash-paid lines, headcount/FTEs, acquired intangibles, PP&E/ROU disposals & net lines!
 *  - RT45-03: Supports partially amortized software retirements (`SW_RET_ACCUM` + `SW_DISPOSAL_NBV` + balanced inference)!
 *  - RT45-05: Full domain guards (`grossRd=0` over-cap, `COMM_CAP_EXCEEDS_GROSS`, `SW_ACCUM_EXCEEDS_GROSS`).
 *  - RT45-06 & RT45-07: Annualized / annual-only implied useful life, coherent primary-sheet metrics & no `Math.abs` masking!
 *  - RT45-11, RT45-12, RT45-13, RT45-15: Native-currency floor formatting, unambiguous rate normalization, month-to-year
 *             useful life conversion, IAS 36.114 impairment reversal support, 64-col header scan & full memo refs/reviewer!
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

export interface SoftwareCapCellRef {
  sheet: string;
  address: string;
  label: string;
}

export type SoftwareCapCheckKind =
  | "SWCAP_RD_BRIDGE_PROOF"
  | "SWCAP_ROLLFORWARD_PROOF"
  | "SWCAP_NBV_PROOF"
  | "SWCAP_COMMISSION_PROOF"
  | "SWCAP_QUALITY_WATCH"
  | "SWCAP_EVAL_ERROR";

export interface SoftwareCapAuditCheck {
  id: string;
  kind: SoftwareCapCheckKind;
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
  refs: SoftwareCapCellRef[];
}

export interface SoftwareCapPeriodSchedule {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  grossRdSpend?: number;
  swCapAdditions?: number;
  netRdExpense?: number;
  reportedCapRate?: number;
  begSwGross?: number;
  swRetirements?: number;
  swRetirementsAccum?: number;
  swDisposalNbv?: number;
  endSwGross?: number;
  begSwAccum?: number;
  swAmortExpense?: number;
  swImpairment?: number;
  endSwAccum?: number;
  begSwNbv?: number;
  endSwNbv?: number;
  swUsefulLifeYears?: number;
  grossCommIncurred?: number;
  commCapitalized?: number;
  commAmortExpense?: number;
  commImpairment?: number;
  netCommExpense?: number;
  begDefComm?: number;
  endDefComm?: number;
  commAmortLifeYears?: number;
  refs: SoftwareCapCellRef[];
}

export interface SoftwareCapMetrics {
  standardLabel: string;
  periodCount: number;
  hasSoftwareCap: boolean;
  hasDeferredCommissions: boolean;
  hasRdBridge: boolean;
  latestSwCapAdditions?: number;
  latestSwCapCurrency?: string;
  latestSwCapPeriod?: string;
  latestEndSwNbv?: number;
  latestEndSwNbvCurrency?: string;
  latestEndSwNbvPeriod?: string;
  latestRdCapRatePct?: number;
  latestEndDefComm?: number;
  latestEndDefCommCurrency?: string;
  latestEndDefCommPeriod?: string;
  latestImpliedSwLifeYears?: number;
}

export interface SoftwareCapAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: SoftwareCapMetrics;
  schedule: SoftwareCapPeriodSchedule[];
  checks: SoftwareCapAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface SoftwareCapAuditOptions {
  materiality?: number;
  currency?: string;
}

type SwCapKey =
  | "SW_USEFUL_LIFE_YRS"
  | "COMM_AMORT_LIFE_YRS"
  | "REPORTED_CAP_RATE"
  | "GROSS_RD_SPEND"
  | "SW_CAP_ADDITIONS"
  | "NET_RD_EXPENSE"
  | "BEG_SW_GROSS"
  | "END_SW_GROSS"
  | "SW_RETIREMENTS"
  | "SW_RET_ACCUM"
  | "SW_DISPOSAL_NBV"
  | "BEG_SW_ACCUM"
  | "END_SW_ACCUM"
  | "SW_AMORT_EXPENSE"
  | "SW_IMPAIRMENT"
  | "BEG_SW_NBV"
  | "END_SW_NBV"
  | "GROSS_COMM_INCURRED"
  | "COMM_CAPITALIZED"
  | "COMM_AMORT_EXPENSE"
  | "COMM_IMPAIRMENT"
  | "NET_COMM_EXPENSE"
  | "BEG_DEF_COMM"
  | "END_DEF_COMM";

const NON_MONETARY_KEYS = new Set<SwCapKey>(["SW_USEFUL_LIFE_YRS", "COMM_AMORT_LIFE_YRS", "REPORTED_CAP_RATE"]);
const RATE_KEYS = new Set<SwCapKey>(["REPORTED_CAP_RATE"]);
const LIFE_KEYS = new Set<SwCapKey>(["SW_USEFUL_LIFE_YRS", "COMM_AMORT_LIFE_YRS"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|€)\b|€/.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/.test(text)) return "GBP";
  if (/\b(?:JPY|¥)\b|¥/.test(text)) return "JPY";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bHKD\b|HK\$/i.test(text)) return "HKD";
  if (/\bSGD\b|S\$/i.test(text)) return "SGD";
  if (/\bNZD\b|NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|MX\$/i.test(text)) return "MXN";
  if (/\bBRL\b|R\$/i.test(text)) return "BRL";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bUSD\b|US\$|\$/.test(text)) return "USD";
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

function fmtYears(v: number): string {
  return `${v.toFixed(2)} yrs`;
}

function inferScaleFromText(text: string): number {
  const lower = text.toLowerCase();
  if (/(?:\bin\s+billions\b|\$b\b|\(\s*\$?\s*in\s+billions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|inr|\$|€|£|₹)?\s*b(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000_000;
  }
  if (/(?:\bin\s+millions\b|\$m\b|\(\s*\$?\s*in\s+millions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|inr|\$|€|£|₹)?\s*m(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000;
  }
  if (
    /(?:\bin\s+(?:thousands|000s?|'000|1000s?)\b|\$k\b|\(\s*\$?\s*(?:in\s+)?(?:thousands?|000s?|'000|1000s?)\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|inr|\$|€|£|₹)?\s*(?:k|000s?|'000|1000s?|thousands?)\s*\))/i.test(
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

// RT45-12: Only scale unformatted whole-number percentages >= 2 (e.g. `25` -> `0.25`); preserve `(1, 2)` (e.g. `1.5` = 150%) so domain guard flags out-of-range rates!
function normalizeRateValue(raw: number, cell: XlsxCellModel): number {
  const nf = (cell.numFmt ?? "").replace(/"[^"]*"/g, "").replace(/\\./g, "");
  const isPctFmt = nf.includes("%") || (typeof cell.cachedValue === "string" && cell.cachedValue.includes("%"));
  if (!isPctFmt && Math.abs(raw) >= 2 && Math.abs(raw) <= 100) {
    return raw / 100;
  }
  return raw;
}

function normalizeLabel(s: string): string {
  return s
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/\s+/g, " ")
    .trim();
}

// RT45-04: Expand context to cover ASU 2018-15 cloud computing implementation costs, website development, deferred contract costs!
function isSoftwareCapContext(text: string): boolean {
  return /\b(?:asc\s*350[\s-]*40|asc\s*985[\s-]*20|asc\s*340[\s-]*40|asu\s*2018[\s-]*15|ias\s*38|ifrs\s*15\.91|internal[\s-]*use\s+software|capitalized\s+software|software\s+capitalization|software\s+development\s+costs?|website\s+(?:and\s+internal[\s-]*use\s+)?(?:software|development)|cloud\s+computing\s+(?:arrangement\s+)?implementation\s+costs?|deferred\s+(?:sales\s+)?commissions?|deferred\s+contract\s+(?:acquisition\s+)?costs?|capitalized\s+contract\s+(?:acquisition\s+)?costs?)\b/i.test(
    text,
  );
}

function isIfrsContext(text: string): boolean {
  return /\b(?:ias\s*38|ifrs\s*15|ifrs)\b/i.test(text);
}

function isUsGaapContext(text: string): boolean {
  return /\b(?:asc\s*350[\s-]*40|asc\s*985[\s-]*20|asc\s*340[\s-]*40|asu\s*2018[\s-]*15|us\s*gaap|u\.s\.\s*gaap)\b/i.test(text);
}

function detectRowScaleMultiplier(label: string, sheetScale: number): number {
  const local = inferScaleFromText(label);
  if (local !== 1) return local;
  return sheetScale;
}

const NON_SW_ASSET_RE =
  /\b(?:acquired\s+intangibles?|intangible\s+assets?|customer\s+relationships?|patents?|trademarks?|trade\s+names?|brands?|debt\s+issuance|leases?|rou\b|right[\s-]*of[\s-]*use|pp&e|property(?:,?\s+plant)?|equipment|buildings?|machinery|fixed\s+assets?|goodwill|inventory|receivables?|loans?|cip\b|hfs\b|held[\s-]*for[\s-]*sale|investments?|securities|stock|shares?|treasury|pension)\b/i;

function classifySwCapRow(rawLabel: string, sheetHasCommContext: boolean): SwCapKey | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;

  // RT45-02: Reject top-level financial statement totals, revenue, cash-basis payments, headcount/FTEs!
  if (
    /^(?:note|memo|total\s+assets|total\s+liabilities|total\s+equity|revenue|total\s+revenue|software\s+revenue|saas\s+(?:subscription\s+)?revenue|commission\s+revenue|ebitda|adjusted\s+ebitda|net\s+income|cash\s+flow)/i.test(
      l,
    )
  ) {
    return null;
  }
  if (/\b(?:headcount|ftes?|employees?|engineers?|developers?\s+count|cash\s+paid|cash\s+outflow|payments?\s+for)\b/i.test(l)) {
    return null;
  }

  // 1. Useful Life & Amortization Period rows (supports years OR months! RT45-02 & RT45-15)
  if (
    /\b(?:commission|contract\s+cost|customer\s+benefit)\b/i.test(l) &&
    /\b(?:useful\s+life|amortization\s+period|benefit\s+period|life\s*\(?(?:years?|months?)\)?)\b/i.test(l)
  ) {
    return "COMM_AMORT_LIFE_YRS";
  }
  if (
    /\b(?:software|internal[\s-]*use|cloud\s+computing|website)\b/i.test(l) &&
    /\b(?:useful\s+life|amortization\s+period|life\s*\(?(?:years?|months?)\)?)\b/i.test(l) &&
    !NON_SW_ASSET_RE.test(l)
  ) {
    return "SW_USEFUL_LIFE_YRS";
  }
  if (
    /\b(?:estimated|weighted[\s-]*average)\s+useful\s+life\b/i.test(l) &&
    !/\b(?:commission|contract\s+cost|customer)\b/i.test(l) &&
    !NON_SW_ASSET_RE.test(l)
  ) {
    return "SW_USEFUL_LIFE_YRS";
  }

  // 2. Reported Capitalization Rate (%)
  if (
    /\b(?:software|r&d|r\s*&\s*d|development|engineering)\s+capitalization\s+(?:rate|ratio|%)\b|\bcapitalization\s+rate\s*(?:\(%?\s*(?:of\s+)?r&d\))?/i.test(
      l,
    )
  ) {
    return "REPORTED_CAP_RATE";
  }
  if (/%|\b(?:ratio|margin|pct|percent|multiple|days|months)\b/i.test(l)) return null;

  // 3. Branch C: ASC 340-40 / IFRS 15.91 Deferred Sales Commissions & Contract Acquisition Costs
  const isCommRow =
    /\b(?:commission|commissions|deferred\s+contract\s+(?:acquisition\s+)?costs?|contract\s+acquisition\s+costs?|capitalized\s+contract\s+(?:acquisition\s+)?costs?)\b/i.test(
      l,
    );
  if (isCommRow) {
    if (/\b(?:beginning|opening)\b/i.test(l)) return "BEG_DEF_COMM";
    if (/\b(?:ending|closing)\b/i.test(l)) return "END_DEF_COMM";
    if (/\b(?:impairment|write[\s-]*off|write[\s-]*down)\b/i.test(l)) return "COMM_IMPAIRMENT";
    if (/\bamortization\b/i.test(l)) return "COMM_AMORT_EXPENSE";
    if (/\b(?:gross|total)\s+(?:sales\s+)?commissions?\s*(?:incurred|paid|earned)?\b/i.test(l)) return "GROSS_COMM_INCURRED";
    if (
      /\b(?:capitalized|capitalization|additions?|deferred\s+commission\s+additions?|costs?\s+capitalized|commissions?\s+capitalized)\b/i.test(l) &&
      !/\b(?:net\s+balance|ending|beginning|opening|closing|expense|deferred\s+contract\s+(?:acquisition\s+)?costs?$)\b/i.test(l)
    ) {
      return "COMM_CAPITALIZED";
    }
    if (/\b(?:net\s+(?:sales\s+)?commission\s+expense|p&l\s+commission\s+expense|(?:sales\s+)?commission\s+expenses?(?:\s*,?\s*net)?)\b/i.test(l)) {
      return "NET_COMM_EXPENSE";
    }
    if (/\b(?:deferred\s+(?:sales\s+)?commissions?|deferred\s+contract\s+(?:acquisition\s+)?costs?)\s*(?:,\s*net|\s+balance)?$/i.test(l)) {
      return "END_DEF_COMM";
    }
    return null;
  }

  // 4. Branch A: R&D Capitalization Bridge (RT45-02: require explicit cost/spend noun; RT45-04: support trailing ", gross" and plural "expenses"!)
  if (
    /\b(?:gross|total)\s+(?:r&d|r\s*&\s*d|research\s+(?:and|&)\s+development|engineering)\s+(?:spend|costs?|incurred|expenditures?|expenses?)\b|\b(?:r&d|research\s+(?:and|&)\s+development)\s*(?:,\s*gross|\s+(?:spend\s+)?before\s+capitalization)\b/i.test(
      l,
    )
  ) {
    return "GROSS_RD_SPEND";
  }
  if (
    /\b(?:p&l\s+|net\s+|expensed\s+)?(?:r&d|r\s*&\s*d|research\s+(?:and|&)\s+development)\s+expenses?(?:\s*,?\s*net(?:\s+of\s+capitaliz\w+)?)?\b|\bexpensed\s+(?:r&d|research\s+(?:and|&)\s+development)\b/i.test(
      l,
    ) &&
    !/\b(?:gross|before\s+capitalization|total\s+incurred)\b/i.test(l)
  ) {
    return "NET_RD_EXPENSE";
  }

  // 5. Branch B: Capitalized Software Gross, Accum Amort, Retirements (Gross & Accum), NBV & Additions
  // RT45-02: Check "net of accumulated amortization" / explicit NBV rows BEFORE `isAccumAmort`!
  if (
    /\b(?:beginning|opening)\b/i.test(l) &&
    /\b(?:gross\s+(?:capitalized\s+)?(?:internal[\s-]*use\s+)?software|(?:capitalized\s+)?(?:internal[\s-]*use\s+)?software(?:\s+development)?(?:\s+costs?)?\s*,?\s*gross|gross\s+software\s+development\s+costs?)\b/i.test(
      l,
    )
  ) {
    return "BEG_SW_GROSS";
  }
  if (
    /\b(?:ending|closing)\b/i.test(l) &&
    /\b(?:gross\s+(?:capitalized\s+)?(?:internal[\s-]*use\s+)?software|(?:capitalized\s+)?(?:internal[\s-]*use\s+)?software(?:\s+development)?(?:\s+costs?)?\s*,?\s*gross|gross\s+software\s+development\s+costs?)\b/i.test(
      l,
    )
  ) {
    return "END_SW_GROSS";
  }

  // RT45-02: Net Book Value (Beg/End) including "Capitalized software, net of accumulated amortization", "Capitalized software costs, net", "Website and internal-use software"
  if (
    /\b(?:beginning|opening)\b/i.test(l) &&
    /\b(?:capitalized\s+(?:internal[\s-]*use\s+)?software|internal[\s-]*use\s+software|software\s+development\s+costs?|website\s+and\s+internal[\s-]*use\s+software|cloud\s+computing\s+(?:arrangement\s+)?implementation\s+costs?)\b/i.test(
      l,
    ) &&
    !/\baccum(?:ulated|\.?)\s+amort(?:ization|\.?)\b/i.test(l.replace(/\bnet\s+of\s+accum(?:ulated|\.?)\s+amort(?:ization|\.?)/gi, ""))
  ) {
    return "BEG_SW_NBV";
  }
  if (
    /\b(?:ending|closing)\b/i.test(l) &&
    /\b(?:capitalized\s+(?:internal[\s-]*use\s+)?software|internal[\s-]*use\s+software|software\s+development\s+costs?|website\s+and\s+internal[\s-]*use\s+software|cloud\s+computing\s+(?:arrangement\s+)?implementation\s+costs?)\b/i.test(
      l,
    ) &&
    !/\baccum(?:ulated|\.?)\s+amort(?:ization|\.?)\b/i.test(l.replace(/\bnet\s+of\s+accum(?:ulated|\.?)\s+amort(?:ization|\.?)/gi, ""))
  ) {
    return "END_SW_NBV";
  }
  if (
    /\b(?:net\s+capitalized\s+(?:internal[\s-]*use\s+)?software|(?:capitalized\s+)?(?:internal[\s-]*use\s+)?software(?:\s+development)?(?:\s+costs?)?\s*,?\s*(?:net(?:\s+of\s+accum(?:ulated|\.?)\s+amort(?:ization|\.?))?|nbv)|website\s+and\s+internal[\s-]*use\s+software(?:\s*,?\s*net)?)\b/i.test(
      l,
    ) &&
    !/\b(?:additions?|amortization\s+expense|impairment|disposals?|retirements?)\b/i.test(l)
  ) {
    return "END_SW_NBV";
  }

  // RT45-03: Accumulated Amortization on Retired/Disposed Software (check BEFORE generic Accum Amort and generic Retirements!)
  if (
    /\baccum(?:ulated|\.?)\s+amort(?:ization|\.?)\b/i.test(l) &&
    /\b(?:retire(?:d|ments?)|dispos(?:ed|als?)|write[\s-]*offs?)\b/i.test(l) &&
    !NON_SW_ASSET_RE.test(l)
  ) {
    return "SW_RET_ACCUM";
  }

  // RT45-02: Accumulated Amortization — strictly exclude acquired intangibles, customer relationships, patents, debt issuance, leases!
  const isAccumAmort = /\baccum(?:ulated|\.?)\s+amort(?:ization|\.?)\b/i.test(l);
  if (isAccumAmort) {
    if (NON_SW_ASSET_RE.test(l)) return null;
    if (/\b(?:beginning|opening)\b/i.test(l)) return "BEG_SW_ACCUM";
    if (/\b(?:ending|closing)\b/i.test(l)) return "END_SW_ACCUM";
    if (/\b(?:software|internal[\s-]*use|development|website|cloud\s+computing)\b/i.test(l) || !sheetHasCommContext) {
      return "END_SW_ACCUM";
    }
    return null;
  }

  // RT45-03: Net Book Value of Software Disposals / Loss on Disposal
  if (
    /\b(?:net\s+book\s+value\s+of\s+(?:software\s+)?(?:disposals?|retirements?)|(?:disposals?|retirements?)\s+of\s+(?:capitalized\s+)?software\s*,?\s*net|loss\s+on\s+disposal\s+of\s+(?:capitalized\s+)?software)\b/i.test(
      l,
    )
  ) {
    return "SW_DISPOSAL_NBV";
  }

  // RT45-02: Software Retirements — strictly reject PP&E / fixed asset / equipment / customer disposals!
  if (
    /\b(?:retirements?|disposals?|write[\s-]*offs?\s+of\s+fully\s+amortized|fully\s+amortized\s+software\s+retired)\b/i.test(l) &&
    !NON_SW_ASSET_RE.test(l) &&
    !/\b(?:debt|customer)\b/i.test(l)
  ) {
    return "SW_RETIREMENTS";
  }

  // RT45-02: Software Impairment — strictly reject ROU / PP&E / Goodwill / Intangible / Investment write-downs!
  if (
    /\b(?:impairment|write[\s-]*down|abandoned\s+(?:software\s+)?projects?)\b/i.test(l) &&
    !NON_SW_ASSET_RE.test(l)
  ) {
    return "SW_IMPAIRMENT";
  }

  if (
    /\b(?:software\s+amortization(?:\s+expense)?|amortization\s+of\s+(?:capitalized\s+)?(?:internal[\s-]*use\s+)?software|internal[\s-]*use\s+software\s+amortization|capitalized\s+software\s+amortization|amortization\s+of\s+(?:software\s+development|cloud\s+computing\s+(?:arrangement\s+)?implementation)\s+costs?)\b/i.test(
      l,
    ) ||
    (/^amortization\s+expense$/i.test(l) && !sheetHasCommContext)
  ) {
    return "SW_AMORT_EXPENSE";
  }

  // RT45-02 & RT45-04: Capitalized Software Additions (including ASU 2018-15 cloud computing implementation costs, "Additions to internal-use software", "Software development costs", strictly excluding `\bnet\b` / `net of`!)
  if (
    /\b(?:less:?\s*)?(?:capitalized\s+(?:internal[\s-]*use\s+)?software(?:\s+development)?(?:\s+costs?|\s+additions?)?|internal[\s-]*use\s+software\s+(?:additions?|capitalized)|additions?\s+to\s+(?:capitalized\s+)?(?:internal[\s-]*use\s+)?software|software\s+(?:development\s+)?costs?(?:\s+capitalized)?|software\s+capitalization\s+additions?|development\s+costs?\s+capitalized|(?:capitalized\s+)?cloud\s+computing\s+(?:arrangement\s+)?implementation\s+costs?(?:\s*\(asu\s*2018[\s-]*15\))?)\b/i.test(
      l,
    ) &&
    !/\b(?:accumulated|amortization|beginning|ending|opening|closing|net|nbv|impairment|gross\s+capitalized|useful\s+life|rate|ratio)\b/i.test(
      l,
    )
  ) {
    return "SW_CAP_ADDITIONS";
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  ref: SoftwareCapCellRef;
}

// RT45-15: Raise header scan caps to 25 rows x 64 cols (supports 36–60 month SaaS schedules!)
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

function emptyReport(sourceName: string, currency: string, warnings: string[]): SoftwareCapAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 350-40 / ASC 340-40",
      periodCount: 0,
      hasSoftwareCap: false,
      hasDeferredCommissions: false,
      hasRdBridge: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runSoftwareCapAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: SoftwareCapAuditOptions,
): SoftwareCapAuditReport {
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

  const checks: SoftwareCapAuditCheck[] = [];
  const schedule: SoftwareCapPeriodSchedule[] = [];
  const seenCurrencies = new Set<string>();
  let primaryCurrency: string | undefined;
  let primarySheetName: string | undefined;
  let hasAnyIfrs = false;
  let hasAnyGaap = false;
  let hasAsc985 = false;
  let hasSoftwareCap = false;
  let hasDeferredCommissions = false;
  let hasRdBridge = false;
  let anySheetMatched = false;

  const pushCheck = (c: Omit<SoftwareCapAuditCheck, "id">) => {
    checks.push({ id: `SW-${checks.length + 1}`, ...c });
  };

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const bannerParts: string[] = [sheet.name];
    for (let r = 0; r < Math.min(sheet.rowCount, 5); r++) {
      for (let c = 0; c < Math.min(sheet.colCount, 6); c++) {
        const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
        if (!cell) continue;
        const v = cell.evaluatedValue ?? cell.cachedValue;
        if (typeof v === "string" && v.trim()) bannerParts.push(v.trim());
      }
    }
    const bannerText = bannerParts.join(" ");
    const sheetContext = isSoftwareCapContext(bannerText);
    const sheetHasCommContext = /\b(?:commission|commissions|asc\s*340[\s-]*40|ifrs\s*15\.91|contract\s+acquisition)\b/i.test(bannerText);

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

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

    const matchedRows: Array<{ row: number; label: string; key: SwCapKey }> = [];
    const distinctKeys = new Set<SwCapKey>();
    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      if (!lblCell) continue;
      const lbl = String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim();
      if (!lbl) continue;
      const key = classifySwCapRow(lbl, sheetHasCommContext);
      if (key) {
        matchedRows.push({ row: r, label: lbl, key });
        distinctKeys.add(key);
      }
    }

    const minKeys = sheetContext ? 2 : 3;
    const hasCoreAnchor =
      distinctKeys.has("SW_CAP_ADDITIONS") ||
      distinctKeys.has("BEG_SW_GROSS") ||
      distinctKeys.has("END_SW_GROSS") ||
      distinctKeys.has("BEG_SW_NBV") ||
      distinctKeys.has("END_SW_NBV") ||
      distinctKeys.has("COMM_CAPITALIZED") ||
      distinctKeys.has("BEG_DEF_COMM") ||
      distinctKeys.has("END_DEF_COMM");
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetScale = inferScaleFromText(bannerText);
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;
    if (!primarySheetName) primarySheetName = sheet.name;

    const sheetIfrs = isIfrsContext(bannerText);
    const sheetGaap = isUsGaapContext(bannerText);
    if (/\basc\s*985[\s-]*20\b/i.test(bannerText)) hasAsc985 = true;
    if (sheetIfrs && !sheetGaap) hasAnyIfrs = true;
    else if (sheetGaap) hasAnyGaap = true;

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * sheetScale, 1);
    const rateTol = 0.0005;

    let prevGross: { period: string; val: number; ref: SoftwareCapCellRef; seq?: number; gran?: string } | null = null;
    let prevAccum: { period: string; val: number; ref: SoftwareCapCellRef; seq?: number; gran?: string } | null = null;
    let prevNbv: { period: string; val: number; ref: SoftwareCapCellRef; seq?: number; gran?: string } | null = null;
    let prevDefComm: { period: string; val: number; ref: SoftwareCapCellRef; seq?: number; gran?: string } | null = null;

    for (const pc of periodCols) {
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<SwCapKey, ExtractedCell>();
      const errKeys = new Set<SwCapKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "SWCAP_EVAL_ERROR",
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
        if (m.has(mr.key)) {
          warnings.push(`Sheet "${sheet.name}" (${period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        let val = rawNum;
        if (RATE_KEYS.has(mr.key)) {
          val = normalizeRateValue(rawNum, cell);
        } else if (LIFE_KEYS.has(mr.key)) {
          // RT45-15: Convert stated useful life in months (e.g. "Software Useful Life (Months): 36") -> years!
          val = /\bmonths?\b/i.test(mr.label) ? rawNum / 12 : rawNum;
        } else if (!NON_MONETARY_KEYS.has(mr.key)) {
          const mult = detectRowScaleMultiplier(mr.label, sheetScale);
          val = rawNum * mult;
        }
        m.set(mr.key, {
          value: val,
          rawValue: rawNum,
          label: mr.label,
          ref: { sheet: sheet.name, address: addr, label: mr.label },
        });
      }

      if (m.size === 0 && errKeys.size === 0) continue;
      const hasErr = (...keys: SwCapKey[]) => keys.some((k) => errKeys.has(k));

      const grossRd = m.get("GROSS_RD_SPEND");
      const swAdd = m.get("SW_CAP_ADDITIONS");
      const netRd = m.get("NET_RD_EXPENSE");
      const repCapRate = m.get("REPORTED_CAP_RATE");
      const begGross = m.get("BEG_SW_GROSS");
      const swRet = m.get("SW_RETIREMENTS");
      const swRetAccum = m.get("SW_RET_ACCUM");
      const swDispNbv = m.get("SW_DISPOSAL_NBV");
      const endGross = m.get("END_SW_GROSS");
      const begAccum = m.get("BEG_SW_ACCUM");
      const swAmort = m.get("SW_AMORT_EXPENSE");
      const swImp = m.get("SW_IMPAIRMENT");
      const endAccum = m.get("END_SW_ACCUM");
      const begNbv = m.get("BEG_SW_NBV");
      const endNbv = m.get("END_SW_NBV");
      const swLife = m.get("SW_USEFUL_LIFE_YRS");
      const grossComm = m.get("GROSS_COMM_INCURRED");
      const commCap = m.get("COMM_CAPITALIZED");
      const commAmort = m.get("COMM_AMORT_EXPENSE");
      const commImp = m.get("COMM_IMPAIRMENT");
      const netComm = m.get("NET_COMM_EXPENSE");
      const begDefComm = m.get("BEG_DEF_COMM");
      const endDefComm = m.get("END_DEF_COMM");
      const commLife = m.get("COMM_AMORT_LIFE_YRS");

      const isContraSwAdd = swAdd !== undefined && /^(?:less\b|\(\s*less\b|deduct\b|contra\b)/i.test(swAdd.label.trim());
      const swAddSigned = swAdd ? (isContraSwAdd && swAdd.value < 0 ? -swAdd.value : swAdd.value) : undefined;
      const isContraCommCap = commCap !== undefined && /^(?:less\b|\(\s*less\b|deduct\b|contra\b)/i.test(commCap.label.trim());
      const commCapSigned = commCap ? (isContraCommCap && commCap.value < 0 ? -commCap.value : commCap.value) : undefined;

      // RT45-15: IAS 36.114 / IAS 38 impairment reversal preserves signed negative reversal when labeled reversal/recovery on IFRS sheet!
      const isIfrsReversal =
        sheetIfrs && !sheetGaap && swImp !== undefined && /\b(?:reversal|recovery)\b/i.test(swImp.label);
      const swImpCharge = swImp ? (isIfrsReversal ? swImp.value : Math.abs(swImp.value)) : 0;

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        grossRdSpend: grossRd?.value,
        swCapAdditions: swAddSigned,
        netRdExpense: netRd?.value,
        reportedCapRate: repCapRate?.value,
        begSwGross: begGross?.value,
        swRetirements: swRet?.value,
        swRetirementsAccum: swRetAccum?.value,
        swDisposalNbv: swDispNbv?.value,
        endSwGross: endGross?.value,
        begSwAccum: begAccum?.value,
        swAmortExpense: swAmort?.value,
        swImpairment: swImp?.value,
        endSwAccum: endAccum?.value,
        begSwNbv: begNbv?.value,
        endSwNbv: endNbv?.value,
        swUsefulLifeYears: swLife?.value,
        grossCommIncurred: grossComm?.value,
        commCapitalized: commCapSigned,
        commAmortExpense: commAmort?.value,
        commImpairment: commImp?.value,
        netCommExpense: netComm?.value,
        begDefComm: begDefComm?.value,
        endDefComm: endDefComm?.value,
        commAmortLifeYears: commLife?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // ── Domain-Bound Guards (RT45-11: native currency zero floor!) ──
      const zeroCcy = fmtCurrency(0, sheetCurrency);
      const checkNonNeg = (cell: ExtractedCell | undefined, key: SwCapKey, name: string) => {
        if (!hasErr(key) && cell && cell.value < -moneyTol) {
          pushCheck({
            kind: key.startsWith("COMM_") || key.endsWith("_DEF_COMM") ? "SWCAP_COMMISSION_PROOF" : "SWCAP_ROLLFORWARD_PROOF",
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

      checkNonNeg(begGross, "BEG_SW_GROSS", "Beginning Gross Capitalized Software");
      checkNonNeg(endGross, "END_SW_GROSS", "Ending Gross Capitalized Software");
      checkNonNeg(begNbv, "BEG_SW_NBV", "Beginning Net Capitalized Software");
      checkNonNeg(endNbv, "END_SW_NBV", "Ending Net Capitalized Software");
      checkNonNeg(begDefComm, "BEG_DEF_COMM", "Beginning Deferred Commissions");
      checkNonNeg(endDefComm, "END_DEF_COMM", "Ending Deferred Commissions");

      if (!hasErr("SW_CAP_ADDITIONS") && swAdd && swAddSigned !== undefined && swAddSigned < -moneyTol) {
        hasSoftwareCap = true;
        pushCheck({
          kind: "SWCAP_ROLLFORWARD_PROOF",
          accountKey: "SW_CAP_ADDITIONS_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Negative Capitalized Software Additions (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `>= ${zeroCcy}`,
          formattedActual: fmtCurrency(swAdd.value, sheetCurrency),
          detail: `Capitalized Software Additions (${fmtCurrency(swAdd.value, sheetCurrency)}) cannot be negative without a "Less:" contra label.`,
          refs: [swAdd.ref],
        });
      }
      if (!hasErr("COMM_CAPITALIZED") && commCap && commCapSigned !== undefined && commCapSigned < -moneyTol) {
        hasDeferredCommissions = true;
        pushCheck({
          kind: "SWCAP_COMMISSION_PROOF",
          accountKey: "COMM_CAPITALIZED_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Negative Capitalized Commissions (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `>= ${zeroCcy}`,
          formattedActual: fmtCurrency(commCap.value, sheetCurrency),
          detail: `Capitalized Sales Commissions (${fmtCurrency(commCap.value, sheetCurrency)}) cannot be negative without a "Less:" contra label.`,
          refs: [commCap.ref],
        });
      }
      if (!hasErr("REPORTED_CAP_RATE") && repCapRate && (repCapRate.value < -1e-9 || repCapRate.value > 1 + 1e-9)) {
        hasRdBridge = true;
        pushCheck({
          kind: "SWCAP_RD_BRIDGE_PROOF",
          accountKey: "REPORTED_CAP_RATE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Out-of-Range Software Capitalization Rate (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "0.00% .. 100.00%",
          formattedActual: fmtPct(repCapRate.value),
          detail: `Reported Software Capitalization Rate (${fmtPct(repCapRate.value)}) must lie in [0%, 100%].`,
          refs: [repCapRate.ref],
        });
      }
      if (!hasErr("SW_USEFUL_LIFE_YRS") && swLife && (swLife.value <= 0 || swLife.value > 50)) {
        pushCheck({
          kind: "SWCAP_ROLLFORWARD_PROOF",
          accountKey: "SW_USEFUL_LIFE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Software Useful Life (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "> 0 yrs (<= 50 yrs)",
          formattedActual: fmtYears(swLife.value),
          detail: `Stated Software Useful Life (${fmtYears(swLife.value)}) is outside valid accounting bounds.`,
          refs: [swLife.ref],
        });
      }
      if (!hasErr("COMM_AMORT_LIFE_YRS") && commLife && (commLife.value <= 0 || commLife.value > 50)) {
        pushCheck({
          kind: "SWCAP_COMMISSION_PROOF",
          accountKey: "COMM_AMORT_LIFE_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Invalid Commission Benefit Period (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "> 0 yrs (<= 50 yrs)",
          formattedActual: fmtYears(commLife.value),
          detail: `Stated Commission Amortization Period (${fmtYears(commLife.value)}) is outside valid accounting bounds.`,
          refs: [commLife.ref],
        });
      }

      // RT45-05: Over-amortization guard (`|End Accum Amort| > End Gross Cap Software`)!
      if (
        !hasErr("END_SW_GROSS", "END_SW_ACCUM") &&
        endGross &&
        endAccum &&
        endGross.value >= 0 &&
        Math.abs(endAccum.value) > endGross.value + moneyTol
      ) {
        hasSoftwareCap = true;
        pushCheck({
          kind: "SWCAP_NBV_PROOF",
          accountKey: "SW_ACCUM_EXCEEDS_GROSS",
          sheet: sheet.name,
          period,
          title: `Accumulated Amortization Exceeds Gross Capitalized Software (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: endGross.value,
          actualValue: Math.abs(endAccum.value),
          formattedExpected: `<= ${fmtCurrency(endGross.value, sheetCurrency)}`,
          formattedActual: fmtCurrency(Math.abs(endAccum.value), sheetCurrency),
          detail: `Ending Accumulated Amortization (${fmtCurrency(Math.abs(endAccum.value), sheetCurrency)}) exceeds Ending Gross Capitalized Software (${fmtCurrency(endGross.value, sheetCurrency)}) — over-amortized asset.`,
          refs: [endAccum.ref, endGross.ref],
        });
      }

      // ── CHECK 1: R&D Capitalization P&L Bridge & Capitalization Rate Proof ──
      const isGrossRdNeg = grossRd !== undefined && grossRd.value < 0;
      const grossRdMag = grossRd ? Math.abs(grossRd.value) : undefined;
      if (
        !hasErr("GROSS_RD_SPEND", "SW_CAP_ADDITIONS", "NET_RD_EXPENSE") &&
        grossRd &&
        swAdd &&
        netRd &&
        swAddSigned !== undefined &&
        swAddSigned >= -moneyTol
      ) {
        hasRdBridge = true;
        hasSoftwareCap = true;
        const expNetRdSigned = isGrossRdNeg ? grossRd.value + swAddSigned : grossRd.value - swAddSigned;
        const diff = Math.abs(netRd.value - expNetRdSigned);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SWCAP_RD_BRIDGE_PROOF",
          accountKey: "RD_CAP_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok ? `R&D Capitalization P&L Bridge Proof (${period})` : `R&D Capitalization P&L Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNetRdSigned,
          actualValue: netRd.value,
          formattedExpected: fmtCurrency(expNetRdSigned, sheetCurrency),
          formattedActual: fmtCurrency(netRd.value, sheetCurrency),
          detail: ok
            ? `Gross R&D Spend (${fmtCurrency(grossRd.value, sheetCurrency)}) net of Capitalized Software (${fmtCurrency(swAddSigned, sheetCurrency)}) ties to Net P&L R&D Expense (${fmtCurrency(netRd.value, sheetCurrency)}).`
            : `Expected Net P&L R&D Expense ${fmtCurrency(expNetRdSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(netRd.value, sheetCurrency)}.`,
          refs: [grossRd.ref, swAdd.ref, netRd.ref],
        });
      }

      // RT45-05: Fire SW_CAP_EXCEEDS_RD even when grossRdMag === 0!
      if (
        !hasErr("GROSS_RD_SPEND", "SW_CAP_ADDITIONS") &&
        grossRd &&
        swAdd &&
        grossRdMag !== undefined &&
        swAddSigned !== undefined &&
        swAddSigned > grossRdMag + moneyTol
      ) {
        hasRdBridge = true;
        hasSoftwareCap = true;
        pushCheck({
          kind: "SWCAP_RD_BRIDGE_PROOF",
          accountKey: "SW_CAP_EXCEEDS_RD",
          sheet: sheet.name,
          period,
          title: `Capitalized Software Exceeds Gross R&D Spend (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: grossRdMag,
          actualValue: swAddSigned,
          formattedExpected: `<= ${fmtCurrency(grossRdMag, sheetCurrency)}`,
          formattedActual: fmtCurrency(swAddSigned, sheetCurrency),
          detail: `Capitalized Software Additions (${fmtCurrency(swAddSigned, sheetCurrency)}) exceed Total Gross R&D Spend (${fmtCurrency(grossRdMag, sheetCurrency)}).`,
          refs: [swAdd.ref, grossRd.ref],
        });
      }

      // Reported Software Capitalization Rate Proof
      if (
        !hasErr("GROSS_RD_SPEND", "SW_CAP_ADDITIONS", "REPORTED_CAP_RATE") &&
        grossRd &&
        swAdd &&
        repCapRate &&
        grossRdMag !== undefined &&
        grossRdMag > moneyTol &&
        swAddSigned !== undefined &&
        swAddSigned >= -moneyTol &&
        repCapRate.value >= 0 &&
        repCapRate.value <= 1
      ) {
        hasRdBridge = true;
        const expRate = swAddSigned / grossRdMag;
        const diff = Math.abs(repCapRate.value - expRate);
        const ok = diff <= rateTol;
        pushCheck({
          kind: "SWCAP_RD_BRIDGE_PROOF",
          accountKey: "SW_CAP_RATE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Software Capitalization Rate Proof (${period})` : `Software Capitalization Rate Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expRate,
          actualValue: repCapRate.value,
          formattedExpected: fmtPct(expRate),
          formattedActual: fmtPct(repCapRate.value),
          detail: ok
            ? `Capitalized Software (${fmtCurrency(swAddSigned, sheetCurrency)}) / Gross R&D (${fmtCurrency(grossRdMag, sheetCurrency)}) ties to Reported Capitalization Rate (${fmtPct(repCapRate.value)}).`
            : `Expected Software Capitalization Rate ${fmtPct(expRate)}, but schedule reports ${fmtPct(repCapRate.value)}.`,
          refs: [swAdd.ref, grossRd.ref, repCapRate.ref],
        });
      }

      // ── RT45-01: Smart Impairment Bucket Reconciliation (Gross write-down vs Accum Amort & Impairment vs Separate Allowance) ──
      const retGrossMag = Math.abs(swRet?.value ?? 0);
      const grossExpNoImp = begGross ? begGross.value + (swAddSigned ?? 0) - retGrossMag : undefined;
      const grossExpWithImp = grossExpNoImp !== undefined ? grossExpNoImp - swImpCharge : undefined;
      const impInGross =
        Boolean(swImp && Math.abs(swImpCharge) > moneyTol && begGross && endGross && grossExpWithImp !== undefined && grossExpNoImp !== undefined) &&
        Math.abs(endGross!.value - grossExpWithImp!) <= moneyTol &&
        Math.abs(endGross!.value - grossExpNoImp!) > moneyTol;

      const isAccumContraNeg = begAccum !== undefined && (begAccum.value < -moneyTol || (begAccum.value === 0 && (endAccum?.value ?? 0) < -moneyTol));
      const retAccumMagExplicit = swRetAccum ? Math.abs(swRetAccum.value) : undefined;
      const accumExpNoImpMag =
        begAccum !== undefined
          ? Math.abs(begAccum.value) + Math.abs(swAmort?.value ?? 0) - (retAccumMagExplicit ?? retGrossMag)
          : undefined;
      const accumExpWithImpMag = accumExpNoImpMag !== undefined ? accumExpNoImpMag + swImpCharge : undefined;
      const impInAccum =
        !impInGross &&
        Boolean(swImp && Math.abs(swImpCharge) > moneyTol && begAccum && endAccum && accumExpWithImpMag !== undefined && accumExpNoImpMag !== undefined) &&
        Math.abs(Math.abs(endAccum!.value) - accumExpWithImpMag!) <= moneyTol &&
        Math.abs(Math.abs(endAccum!.value) - accumExpNoImpMag!) > moneyTol;

      // Also if Gross & Accum exist without Beg balances, check if EndGross - |EndAccum| already equals EndNbv (meaning impairment was already reflected in Gross or Accum!)
      const impAlreadyInEndGrossOrAccum =
        impInGross ||
        impInAccum ||
        Boolean(
          swImp &&
            Math.abs(swImpCharge) > moneyTol &&
            endGross &&
            endAccum &&
            endNbv &&
            Math.abs(endNbv.value - (endGross.value - Math.abs(endAccum.value))) <= moneyTol &&
            Math.abs(endNbv.value - (endGross.value - Math.abs(endAccum.value) - swImpCharge)) > moneyTol,
        );

      // ── CHECK 2A: Capitalized Software Gross Cost Rollforward (RT45-01 impairment-aware!) ──
      if (
        !hasErr("BEG_SW_GROSS", "SW_CAP_ADDITIONS", "SW_RETIREMENTS", "SW_IMPAIRMENT", "END_SW_GROSS") &&
        begGross &&
        endGross &&
        begGross.value >= 0 &&
        endGross.value >= 0 &&
        (swAdd || swRet || (swImp && impInGross))
      ) {
        hasSoftwareCap = true;
        const expEndGross = impInGross ? grossExpWithImp! : grossExpNoImp!;
        const diff = Math.abs(endGross.value - expEndGross);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SWCAP_ROLLFORWARD_PROOF",
          accountKey: "SW_GROSS_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `Gross Capitalized Software Rollforward Proof (${period})` : `Gross Capitalized Software Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndGross,
          actualValue: endGross.value,
          formattedExpected: fmtCurrency(expEndGross, sheetCurrency),
          formattedActual: fmtCurrency(endGross.value, sheetCurrency),
          detail: ok
            ? `Beg Gross Cap Software (${fmtCurrency(begGross.value, sheetCurrency)}) + Additions (${fmtCurrency(swAddSigned ?? 0, sheetCurrency)}) − Retirements (${fmtCurrency(retGrossMag, sheetCurrency)})${impInGross ? ` − Direct Impairment Write-Down (${fmtCurrency(swImpCharge, sheetCurrency)})` : ""} ties to End Gross (${fmtCurrency(endGross.value, sheetCurrency)}).`
            : `Expected Ending Gross Capitalized Software ${fmtCurrency(expEndGross, sheetCurrency)}, but schedule reports ${fmtCurrency(endGross.value, sheetCurrency)}.`,
          refs: [begGross.ref, swAdd?.ref, swRet?.ref, impInGross ? swImp?.ref : undefined, endGross.ref].filter(
            (x): x is SoftwareCapCellRef => Boolean(x),
          ),
        });
      }

      // ── RT45-03: Detect partially amortized retirement when SW_RET_ACCUM is NOT explicitly separated! ──
      let inferredRetAccumMag: number | undefined;
      let inferredDisposalNbv = swDispNbv ? Math.abs(swDispNbv.value) : 0;
      if (swRetAccum) {
        inferredRetAccumMag = Math.abs(swRetAccum.value);
        if (!swDispNbv && retGrossMag > inferredRetAccumMag) {
          inferredDisposalNbv = retGrossMag - inferredRetAccumMag;
        }
      } else if (swRet && retGrossMag > moneyTol && begAccum && endAccum && swAmort) {
        const impliedRetAccum = Math.abs(begAccum.value) + Math.abs(swAmort.value) + (impInAccum ? swImpCharge : 0) - Math.abs(endAccum.value);
        if (impliedRetAccum >= -moneyTol && impliedRetAccum < retGrossMag - moneyTol) {
          const candDispNbv = retGrossMag - Math.max(0, impliedRetAccum);
          // Validate against NBV rollforward if available (proves genuine partially amortized disposal, NOT a plug!)
          if (begNbv && endNbv) {
            const expNbvWithDisp =
              begNbv.value + (swAddSigned ?? 0) - Math.abs(swAmort.value) - swImpCharge - candDispNbv;
            if (Math.abs(endNbv.value - expNbvWithDisp) <= moneyTol) {
              inferredRetAccumMag = Math.max(0, impliedRetAccum);
              inferredDisposalNbv = candDispNbv;
            }
          }
        }
      }

      // ── CHECK 2B: Accumulated Amortization Rollforward (RT45-01 impairment-aware + RT45-03 partial-retirement aware!) ──
      if (
        !hasErr("BEG_SW_ACCUM", "SW_AMORT_EXPENSE", "SW_RETIREMENTS", "SW_RET_ACCUM", "SW_IMPAIRMENT", "END_SW_ACCUM") &&
        begAccum &&
        endAccum &&
        (swAmort || swRet || swRetAccum || (swImp && impInAccum))
      ) {
        hasSoftwareCap = true;
        const begMag = Math.abs(begAccum.value);
        const amortMag = Math.abs(swAmort?.value ?? 0);
        const retAccumUsed = inferredRetAccumMag ?? retGrossMag;
        const expEndMag = begMag + amortMag + (impInAccum ? swImpCharge : 0) - retAccumUsed;
        const expEndSigned = isAccumContraNeg ? -expEndMag : expEndMag;
        const diff = Math.abs(endAccum.value - expEndSigned);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SWCAP_ROLLFORWARD_PROOF",
          accountKey: "SW_AMORT_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `Software Accumulated Amortization Rollforward Proof (${period})` : `Software Accumulated Amortization Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndSigned,
          actualValue: endAccum.value,
          formattedExpected: fmtCurrency(expEndSigned, sheetCurrency),
          formattedActual: fmtCurrency(endAccum.value, sheetCurrency),
          detail: ok
            ? `Beg Accum Amort (${fmtCurrency(begAccum.value, sheetCurrency)}) + Amortization (${fmtCurrency(amortMag, sheetCurrency)})${impInAccum ? ` + Impairment (${fmtCurrency(swImpCharge, sheetCurrency)})` : ""} − Retired Accum Amort (${fmtCurrency(retAccumUsed, sheetCurrency)}) ties to End Accum Amort (${fmtCurrency(endAccum.value, sheetCurrency)}).`
            : `Expected Ending Accumulated Amortization ${fmtCurrency(expEndSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(endAccum.value, sheetCurrency)}.`,
          refs: [begAccum.ref, swAmort?.ref, impInAccum ? swImp?.ref : undefined, swRetAccum?.ref ?? swRet?.ref, endAccum.ref].filter(
            (x): x is SoftwareCapCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 2C: Ending Net Book Value (NBV) Proof (RT45-01: ZERO double-subtraction of impairment!) ──
      if (
        !hasErr("END_SW_GROSS", "END_SW_ACCUM", "SW_IMPAIRMENT", "END_SW_NBV") &&
        endGross &&
        endAccum &&
        endNbv &&
        endGross.value >= 0 &&
        endNbv.value >= 0
      ) {
        hasSoftwareCap = true;
        const extraImpSub = impAlreadyInEndGrossOrAccum ? 0 : swImpCharge;
        const expNbv = endGross.value - Math.abs(endAccum.value) - extraImpSub;
        const diff = Math.abs(endNbv.value - expNbv);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SWCAP_NBV_PROOF",
          accountKey: "SW_NBV_GROSS_NET",
          sheet: sheet.name,
          period,
          title: ok ? `Capitalized Software Net Book Value (NBV) Proof (${period})` : `Capitalized Software Net Book Value (NBV) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNbv,
          actualValue: endNbv.value,
          formattedExpected: fmtCurrency(expNbv, sheetCurrency),
          formattedActual: fmtCurrency(endNbv.value, sheetCurrency),
          detail: ok
            ? `End Gross Software (${fmtCurrency(endGross.value, sheetCurrency)}) − End Accum Amort (${fmtCurrency(Math.abs(endAccum.value), sheetCurrency)})${extraImpSub !== 0 ? ` − Separate Impairment (${fmtCurrency(extraImpSub, sheetCurrency)})` : ""} ties to Ending NBV (${fmtCurrency(endNbv.value, sheetCurrency)}).`
            : `Expected Ending Net Capitalized Software ${fmtCurrency(expNbv, sheetCurrency)}, but schedule reports ${fmtCurrency(endNbv.value, sheetCurrency)}.`,
          refs: [endGross.ref, endAccum.ref, extraImpSub !== 0 ? swImp?.ref : undefined, endNbv.ref].filter(
            (x): x is SoftwareCapCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 2D: Direct NBV Rollforward Proof (RT45-01 & RT45-03: accounts for impairment + partial disposal NBV!) ──
      if (
        !hasErr("BEG_SW_NBV", "SW_CAP_ADDITIONS", "SW_AMORT_EXPENSE", "SW_IMPAIRMENT", "SW_DISPOSAL_NBV", "END_SW_NBV") &&
        begNbv &&
        endNbv &&
        begNbv.value >= 0 &&
        endNbv.value >= 0 &&
        (swAdd || swAmort || swImp || inferredDisposalNbv > moneyTol)
      ) {
        hasSoftwareCap = true;
        const expEndNbv = begNbv.value + (swAddSigned ?? 0) - Math.abs(swAmort?.value ?? 0) - swImpCharge - inferredDisposalNbv;
        const diff = Math.abs(endNbv.value - expEndNbv);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SWCAP_ROLLFORWARD_PROOF",
          accountKey: "SW_NBV_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `Net Capitalized Software Rollforward Proof (${period})` : `Net Capitalized Software Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndNbv,
          actualValue: endNbv.value,
          formattedExpected: fmtCurrency(expEndNbv, sheetCurrency),
          formattedActual: fmtCurrency(endNbv.value, sheetCurrency),
          detail: ok
            ? `Beg Net Cap Software (${fmtCurrency(begNbv.value, sheetCurrency)}) + Capitalized Additions (${fmtCurrency(swAddSigned ?? 0, sheetCurrency)}) − Amortization (${fmtCurrency(Math.abs(swAmort?.value ?? 0), sheetCurrency)})${swImp ? ` − Impairment (${fmtCurrency(swImpCharge, sheetCurrency)})` : ""}${inferredDisposalNbv > moneyTol ? ` − Disposed NBV (${fmtCurrency(inferredDisposalNbv, sheetCurrency)})` : ""} ties to End NBV (${fmtCurrency(endNbv.value, sheetCurrency)}).`
            : `Expected Ending Net Capitalized Software ${fmtCurrency(expEndNbv, sheetCurrency)}, but schedule reports ${fmtCurrency(endNbv.value, sheetCurrency)}.`,
          refs: [begNbv.ref, swAdd?.ref, swAmort?.ref, swImp?.ref, swDispNbv?.ref, endNbv.ref].filter(
            (x): x is SoftwareCapCellRef => Boolean(x),
          ),
        });
      }

      // ── CHECK 3: ASC 340-40 / IFRS 15.91 Deferred Sales Commissions Rollforward, Domain & P&L Bridge ──
      // RT45-05: Capitalized Commissions cannot exceed Gross Commissions Incurred!
      if (
        !hasErr("GROSS_COMM_INCURRED", "COMM_CAPITALIZED") &&
        grossComm &&
        commCap &&
        commCapSigned !== undefined &&
        commCapSigned > Math.abs(grossComm.value) + moneyTol
      ) {
        hasDeferredCommissions = true;
        pushCheck({
          kind: "SWCAP_COMMISSION_PROOF",
          accountKey: "COMM_CAP_EXCEEDS_GROSS",
          sheet: sheet.name,
          period,
          title: `Capitalized Commissions Exceed Gross Commissions Incurred (${period})`,
          status: "FAIL",
          severity: "RED",
          expectedValue: Math.abs(grossComm.value),
          actualValue: commCapSigned,
          formattedExpected: `<= ${fmtCurrency(Math.abs(grossComm.value), sheetCurrency)}`,
          formattedActual: fmtCurrency(commCapSigned, sheetCurrency),
          detail: `Capitalized Sales Commissions (${fmtCurrency(commCapSigned, sheetCurrency)}) exceed Gross Sales Commissions Incurred (${fmtCurrency(Math.abs(grossComm.value), sheetCurrency)}).`,
          refs: [commCap.ref, grossComm.ref],
        });
      }

      if (
        !hasErr("BEG_DEF_COMM", "COMM_CAPITALIZED", "COMM_AMORT_EXPENSE", "COMM_IMPAIRMENT", "END_DEF_COMM") &&
        begDefComm &&
        endDefComm &&
        begDefComm.value >= 0 &&
        endDefComm.value >= 0 &&
        (commCap || commAmort || commImp)
      ) {
        hasDeferredCommissions = true;
        const expEndComm = begDefComm.value + (commCapSigned ?? 0) - Math.abs(commAmort?.value ?? 0) - Math.abs(commImp?.value ?? 0);
        const diff = Math.abs(endDefComm.value - expEndComm);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SWCAP_COMMISSION_PROOF",
          accountKey: "COMM_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 340-40 Deferred Commissions Rollforward Proof (${period})` : `ASC 340-40 Deferred Commissions Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndComm,
          actualValue: endDefComm.value,
          formattedExpected: fmtCurrency(expEndComm, sheetCurrency),
          formattedActual: fmtCurrency(endDefComm.value, sheetCurrency),
          detail: ok
            ? `Beg Deferred Commissions (${fmtCurrency(begDefComm.value, sheetCurrency)}) + Capitalized (${fmtCurrency(commCapSigned ?? 0, sheetCurrency)}) − Amortization (${fmtCurrency(Math.abs(commAmort?.value ?? 0), sheetCurrency)})${commImp ? ` − Impairment (${fmtCurrency(Math.abs(commImp.value), sheetCurrency)})` : ""} ties to End Deferred Commissions (${fmtCurrency(endDefComm.value, sheetCurrency)}).`
            : `Expected Ending Deferred Commissions ${fmtCurrency(expEndComm, sheetCurrency)}, but schedule reports ${fmtCurrency(endDefComm.value, sheetCurrency)}.`,
          refs: [begDefComm.ref, commCap?.ref, commAmort?.ref, commImp?.ref, endDefComm.ref].filter((x): x is SoftwareCapCellRef => Boolean(x)),
        });
      }

      if (
        !hasErr("GROSS_COMM_INCURRED", "COMM_CAPITALIZED", "COMM_AMORT_EXPENSE", "COMM_IMPAIRMENT", "NET_COMM_EXPENSE") &&
        grossComm &&
        commCap &&
        commAmort &&
        netComm &&
        commCapSigned !== undefined &&
        commCapSigned >= -moneyTol
      ) {
        hasDeferredCommissions = true;
        const isGrossCommNeg = grossComm.value < 0;
        const amortMag = Math.abs(commAmort.value);
        const impMag = Math.abs(commImp?.value ?? 0);
        const expNetCommSigned = isGrossCommNeg
          ? grossComm.value + commCapSigned - amortMag - impMag
          : grossComm.value - commCapSigned + amortMag + impMag;
        const diff = Math.abs(netComm.value - expNetCommSigned);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "SWCAP_COMMISSION_PROOF",
          accountKey: "COMM_PL_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 340-40 Commission P&L Expense Bridge Proof (${period})` : `ASC 340-40 Commission P&L Expense Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNetCommSigned,
          actualValue: netComm.value,
          formattedExpected: fmtCurrency(expNetCommSigned, sheetCurrency),
          formattedActual: fmtCurrency(netComm.value, sheetCurrency),
          detail: ok
            ? `Gross Commissions (${fmtCurrency(grossComm.value, sheetCurrency)}) − Capitalized (${fmtCurrency(commCapSigned, sheetCurrency)}) + Amortization (${fmtCurrency(amortMag, sheetCurrency)}) ties to Net Commission Expense (${fmtCurrency(netComm.value, sheetCurrency)}).`
            : `Expected Net P&L Commission Expense ${fmtCurrency(expNetCommSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(netComm.value, sheetCurrency)}.`,
          refs: [grossComm.ref, commCap.ref, commAmort.ref, commImp?.ref, netComm.ref].filter((x): x is SoftwareCapCellRef => Boolean(x)),
        });
      }

      // ── CHECK 4: Consecutive-Period Opening Carryforward Proofs ──
      const curParsed = parsePureTemporalPeriod(period);
      const isConsec = (prev: { seq?: number; gran?: string } | null): boolean =>
        Boolean(prev && prev.seq !== undefined && curParsed !== null && prev.gran === curParsed.granularity && curParsed.seq === prev.seq + 1);

      const checkCarry = (
        prev: { period: string; val: number; ref: SoftwareCapCellRef; seq?: number; gran?: string } | null,
        cur: ExtractedCell | undefined,
        key: SwCapKey,
        accountKey: string,
        kind: SoftwareCapCheckKind,
        label: string,
      ) => {
        if (prev && cur && !hasErr(key) && isConsec(prev)) {
          const diff = Math.abs(cur.value - prev.val);
          const ok = diff <= moneyTol;
          pushCheck({
            kind,
            accountKey,
            sheet: sheet.name,
            period,
            title: ok ? `${label} Carryforward Proof (${prev.period} -> ${period})` : `${label} Carryforward Break (${prev.period} -> ${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.val,
            actualValue: cur.value,
            formattedExpected: fmtCurrency(prev.val, sheetCurrency),
            formattedActual: fmtCurrency(cur.value, sheetCurrency),
            detail: ok
              ? `Beginning ${label} (${fmtCurrency(cur.value, sheetCurrency)}) ties to prior Ending balance (${prev.period}).`
              : `Beginning ${label} (${fmtCurrency(cur.value, sheetCurrency)}) does not match prior Ending balance (${fmtCurrency(prev.val, sheetCurrency)}).`,
            refs: [prev.ref, cur.ref],
          });
        }
      };

      checkCarry(prevGross, begGross, "BEG_SW_GROSS", "SW_GROSS_CARRYFORWARD", "SWCAP_ROLLFORWARD_PROOF", "Gross Capitalized Software");
      checkCarry(prevAccum, begAccum, "BEG_SW_ACCUM", "SW_ACCUM_CARRYFORWARD", "SWCAP_ROLLFORWARD_PROOF", "Software Accumulated Amortization");
      checkCarry(prevNbv, begNbv, "BEG_SW_NBV", "SW_NBV_CARRYFORWARD", "SWCAP_ROLLFORWARD_PROOF", "Net Capitalized Software");
      checkCarry(prevDefComm, begDefComm, "BEG_DEF_COMM", "COMM_CARRYFORWARD", "SWCAP_COMMISSION_PROOF", "Deferred Commissions");

      prevGross = endGross && !hasErr("END_SW_GROSS") ? { period, val: endGross.value, ref: endGross.ref, seq: curParsed?.seq, gran: curParsed?.granularity } : null;
      prevAccum = endAccum && !hasErr("END_SW_ACCUM") ? { period, val: endAccum.value, ref: endAccum.ref, seq: curParsed?.seq, gran: curParsed?.granularity } : null;
      prevNbv = endNbv && !hasErr("END_SW_NBV") ? { period, val: endNbv.value, ref: endNbv.ref, seq: curParsed?.seq, gran: curParsed?.granularity } : null;
      prevDefComm = endDefComm && !hasErr("END_DEF_COMM") ? { period, val: endDefComm.value, ref: endDefComm.ref, seq: curParsed?.seq, gran: curParsed?.granularity } : null;

      // ── CHECK 5: Institutional Quality-of-Earnings (QofE) & Earnings-Inflation Watches (AMBER) ──
      if (
        !hasErr("GROSS_RD_SPEND", "SW_CAP_ADDITIONS") &&
        grossRd &&
        swAdd &&
        grossRdMag !== undefined &&
        swAddSigned !== undefined &&
        grossRdMag > moneyTol &&
        swAddSigned > 0 &&
        swAddSigned <= grossRdMag + moneyTol
      ) {
        const capRate = swAddSigned / grossRdMag;
        if (capRate > 0.35) {
          pushCheck({
            kind: "SWCAP_QUALITY_WATCH",
            accountKey: "SW_CAP_RATE_WATCH",
            sheet: sheet.name,
            period,
            title: `Aggressive R&D Capitalization Rate Watch (${fmtPct(capRate)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.35,
            actualValue: capRate,
            formattedExpected: "<= 35.00%",
            formattedActual: fmtPct(capRate),
            detail: `Capitalized Software (${fmtCurrency(swAddSigned, sheetCurrency)}) is ${fmtPct(capRate)} of Gross R&D (${fmtCurrency(grossRdMag, sheetCurrency)}) — exceeds 35% SaaS/Tech QofE benchmark; review ASC 350-40 application-development stage documentation and adjust EBITDA.`,
            refs: [swAdd.ref, grossRd.ref],
          });
        }
      }

      const annualizer = curParsed?.granularity === "QUARTER" ? 4 : curParsed?.granularity === "HALF" ? 2 : 1;
      const isAnnual = annualizer === 1;
      if (!hasErr("SW_AMORT_EXPENSE", "BEG_SW_GROSS", "END_SW_GROSS") && isAnnual && swAmort && Math.abs(swAmort.value) > moneyTol && (begGross || endGross)) {
        const avgGross =
          begGross && endGross ? (begGross.value + endGross.value) / 2 : (endGross?.value ?? begGross!.value);
        if (avgGross > moneyTol) {
          const impliedLife = avgGross / Math.abs(swAmort.value);
          if (impliedLife > 7.0) {
            pushCheck({
              kind: "SWCAP_QUALITY_WATCH",
              accountKey: "SW_LIFE_WATCH",
              sheet: sheet.name,
              period,
              title: `Extended Implied Software Useful Life Watch (${fmtYears(impliedLife)}) (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 7.0,
              actualValue: impliedLife,
              formattedExpected: "<= 7.00 yrs",
              formattedActual: fmtYears(impliedLife),
              detail: `Implied software useful life (Avg Gross ${fmtCurrency(avgGross, sheetCurrency)} / Amortization ${fmtCurrency(Math.abs(swAmort.value), sheetCurrency)} = ${fmtYears(impliedLife)}) exceeds 7.0-year institutional software benchmark — verify amortization policy and obsolescence risk.`,
              refs: [begGross?.ref, endGross?.ref, swAmort.ref].filter((x): x is SoftwareCapCellRef => Boolean(x)),
            });
          } else if (swLife && swLife.value > 0 && Math.abs(impliedLife - swLife.value) > 2.0) {
            pushCheck({
              kind: "SWCAP_QUALITY_WATCH",
              accountKey: "SW_LIFE_DIVERGENCE_WATCH",
              sheet: sheet.name,
              period,
              title: `Implied vs. Stated Software Useful Life Divergence (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: swLife.value,
              actualValue: impliedLife,
              formattedExpected: fmtYears(swLife.value),
              formattedActual: fmtYears(impliedLife),
              detail: `Implied software useful life (${fmtYears(impliedLife)}) diverges by >2.0 yrs from stated policy (${fmtYears(swLife.value)}) — inspect fully amortized assets still in Gross Cost or mid-year launch timing.`,
              refs: [swLife.ref, swAmort.ref],
            });
          }
        }
      }

      if (!hasErr("COMM_AMORT_EXPENSE", "BEG_DEF_COMM", "END_DEF_COMM") && isAnnual && commAmort && Math.abs(commAmort.value) > moneyTol && (begDefComm || endDefComm)) {
        const avgDefComm =
          begDefComm && endDefComm ? (begDefComm.value + endDefComm.value) / 2 : (endDefComm?.value ?? begDefComm!.value);
        if (avgDefComm > moneyTol) {
          const impliedCommLife = avgDefComm / Math.abs(commAmort.value);
          if (impliedCommLife > 6.0) {
            pushCheck({
              kind: "SWCAP_QUALITY_WATCH",
              accountKey: "COMM_LIFE_WATCH",
              sheet: sheet.name,
              period,
              title: `Extended Commission Benefit Period Watch (${fmtYears(impliedCommLife)}) (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 6.0,
              actualValue: impliedCommLife,
              formattedExpected: "<= 6.00 yrs",
              formattedActual: fmtYears(impliedCommLife),
              detail: `Implied ASC 340-40 commission amortization period (${fmtYears(impliedCommLife)}) exceeds 6.0-year SaaS customer benefit norm — verify customer retention assumptions and renewal commission comparability.`,
              refs: [begDefComm?.ref, endDefComm?.ref, commAmort.ref].filter((x): x is SoftwareCapCellRef => Boolean(x)),
            });
          }
        }
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across software capitalization / deferred commission schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  // RT45-15: Preserve ASC 985-20 when banner cites ASC 985-20!
  const swStd = hasAsc985 ? "ASC 350-40 / ASC 985-20" : "ASC 350-40";
  const standardLabel =
    hasAnyIfrs && !hasAnyGaap
      ? "IAS 38 / IFRS 15"
      : hasSoftwareCap && hasDeferredCommissions
        ? `${swStd} / ASC 340-40`
        : hasDeferredCommissions
          ? "ASC 340-40"
          : swStd;

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: SoftwareCapAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedSched = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    return a.periodIndex - b.periodIndex;
  });

  // RT45-07: Prefer coherent primary sheet metrics (avoid mixing USD FY25 with EUR FY24) and NEVER mask invalid negative additions with Math.abs!
  const primaryRev = [...sortedSched.filter((s) => s.sheet === primarySheetName)].reverse();
  const allRev = [...sortedSched].reverse();
  const pick = <T,>(fn: (s: SoftwareCapPeriodSchedule) => T | undefined): { item: SoftwareCapPeriodSchedule; val: T } | undefined => {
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

  const latestAdd = pick((s) => (s.swCapAdditions !== undefined && s.swCapAdditions >= 0 ? s.swCapAdditions : undefined));
  const latestNbv = pick((s) => (s.endSwNbv !== undefined && s.endSwNbv >= 0 ? s.endSwNbv : undefined));
  const latestDefComm = pick((s) => (s.endDefComm !== undefined && s.endDefComm >= 0 ? s.endDefComm : undefined));
  const latestRdPair = pick((s) =>
    s.swCapAdditions !== undefined && s.swCapAdditions >= 0 && s.grossRdSpend !== undefined && Math.abs(s.grossRdSpend) > 0
      ? s.swCapAdditions / Math.abs(s.grossRdSpend)
      : undefined,
  );

  // RT45-06: Annualize quarterly/half-year amortization when computing `latestImpliedSwLifeYears` (preferring annual periods first!)
  const calcImpliedLife = (s: SoftwareCapPeriodSchedule): number | undefined => {
    if (s.swAmortExpense === undefined || Math.abs(s.swAmortExpense) <= 0) return undefined;
    if (s.begSwGross === undefined && s.endSwGross === undefined) return undefined;
    const avgGross =
      s.begSwGross !== undefined && s.endSwGross !== undefined
        ? (s.begSwGross + s.endSwGross) / 2
        : (s.endSwGross ?? s.begSwGross!);
    if (avgGross <= 0) return undefined;
    const p = parsePureTemporalPeriod(s.period);
    const mult = p?.granularity === "QUARTER" ? 4 : p?.granularity === "HALF" ? 2 : 1;
    return avgGross / (Math.abs(s.swAmortExpense) * mult);
  };
  const latestAnnualLife = pick((s) => {
    const p = parsePureTemporalPeriod(s.period);
    if (p && p.granularity !== "YEAR") return undefined;
    return calcImpliedLife(s);
  });
  const latestAnyLife = latestAnnualLife ?? pick(calcImpliedLife);

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      periodCount: schedule.length,
      hasSoftwareCap,
      hasDeferredCommissions,
      hasRdBridge,
      latestSwCapAdditions: latestAdd?.val,
      latestSwCapCurrency: latestAdd?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestSwCapPeriod: latestAdd?.item.period,
      latestEndSwNbv: latestNbv?.val,
      latestEndSwNbvCurrency: latestNbv?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEndSwNbvPeriod: latestNbv?.item.period,
      latestRdCapRatePct: latestRdPair?.val,
      latestEndDefComm: latestDefComm?.val,
      latestEndDefCommCurrency: latestDefComm?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEndDefCommPeriod: latestDefComm?.item.period,
      latestImpliedSwLifeYears: latestAnyLife?.val,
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
  return s.replace(/\|/g, "\\|").replace(/[\r\n]+/g, " ");
}

export function buildSoftwareCapAuditMemoMarkdown(
  report: SoftwareCapAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot ASC 350-40 / IAS 38 Internal-Use Software & ASC 340-40 Deferred Commissions Audit Memo");
  lines.push("");
  lines.push(`- **Client / Source:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel}`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (report.metrics.latestSwCapAdditions !== undefined) {
    lines.push(`- **Capitalized Software Additions:** ${fmtCurrency(report.metrics.latestSwCapAdditions, report.metrics.latestSwCapCurrency ?? report.currency)}${report.metrics.latestSwCapPeriod ? ` (${mdCell(report.metrics.latestSwCapPeriod)})` : ""}`);
  }
  if (report.metrics.latestRdCapRatePct !== undefined) {
    lines.push(`- **R&D Capitalization Rate:** ${fmtPct(report.metrics.latestRdCapRatePct)}`);
  }
  if (report.metrics.latestEndSwNbv !== undefined) {
    lines.push(`- **Ending Net Capitalized Software (NBV):** ${fmtCurrency(report.metrics.latestEndSwNbv, report.metrics.latestEndSwNbvCurrency ?? report.currency)}${report.metrics.latestEndSwNbvPeriod ? ` (${mdCell(report.metrics.latestEndSwNbvPeriod)})` : ""}`);
  }
  if (report.metrics.latestImpliedSwLifeYears !== undefined) {
    lines.push(`- **Implied Software Useful Life:** ${fmtYears(report.metrics.latestImpliedSwLifeYears)}`);
  }
  if (report.metrics.latestEndDefComm !== undefined) {
    lines.push(`- **Ending Deferred Commissions (ASC 340-40):** ${fmtCurrency(report.metrics.latestEndDefComm, report.metrics.latestEndDefCommCurrency ?? report.currency)}${report.metrics.latestEndDefCommPeriod ? ` (${mdCell(report.metrics.latestEndDefCommPeriod)})` : ""}`);
  }
  lines.push("");
  // RT45-13: Include Cells & Detail columns for full workpaper auditability!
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 350-40 / IAS 38 & ASC 340-40 software capitalization & commissions verifier)._`,
  );
  return lines.join("\n");
}
