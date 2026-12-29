/**
 * Crossfoot v3.3.0 — Institutional LBO / Debt Schedule, PIK Interest, Cash Sweep
 * & Credit Revolver Waterfall Audit Engine (Round 23 Hardened)!
 *
 * Deterministically audits leveraged buyout (LBO), corporate debt, and private credit schedules:
 *  1. Multi-Tranche Debt Roll-Forward Waterfall:
 *     Beginning Debt + Draws/Issuances + PIK Interest - Mandatory Amortization - Optional Cash Sweep === Ending Debt
 *     (sign-normalized for positive or negative repayment conventions + explicit Uncapitalized PIK detection!)
 *  2. Same-Granularity Inter-Period Debt Continuity:
 *     Beginning Debt(t) === Ending Debt(t-1) for every tranche across consecutive periods (FY->FY, Q->Q, Y1->Y2)
 *  3. Negative Debt / Over-Repayment Guard:
 *     HARD-FAIL if any debt tranche Ending Balance < 0 (missing MIN() cash sweep cap!)
 *  4. Credit Revolver Commitment Limit Guard:
 *     HARD-FAIL if Revolver Ending Balance > Facility Commitment / Credit Limit
 *  5. Cash Interest Expense Rate Tie-Out (with Quarterly `0.25x` Proration — RT23-03!):
 *     Verifies Cash Interest against Beginning-Balance AND Average-Balance ((Beg+End)/2) * Cash Rate * PeriodFraction
 *  6. PIK Interest Accrual & Capitalization Tie-Out (with Quarterly `0.25x` Proration):
 *     Verifies PIK Interest === Beginning (or Average) Balance * PIK Rate * PeriodFraction AND capitalization into Ending Debt
 *  7. Per-Sheet Total Debt Consolidation Tie-Out (RT23-05: zero cross-sheet/cross-scale mixing!):
 *     Sum(Tranche Ending Balances on same sheet) === Reported Total Debt on same sheet
 *  8. Per-Sheet Total Interest Expense Sum Tie-Out:
 *     Sum(Tranche Cash Interest + PIK Interest + Commitment Fees on same sheet) === Reported Total Interest Expense
 *  9. Per-Sheet Excess Cash Flow Sweep Cap Guard:
 *     Proves Total Optional Cash Sweep <= Max(0, Cash Available for Optional Debt Repayment)
 * 10. Fail-closed `DEBT_EVAL_ERROR` detection scoped per-tranche and per-global-role (RT23-06!)
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type DebtCheckKind =
  | "DEBT_ROLLFORWARD_WATERFALL"
  | "DEBT_PERIOD_CONTINUITY"
  | "DEBT_NON_NEGATIVE"
  | "REVOLVER_COMMITMENT_CAP"
  | "CASH_INTEREST_TIEOUT"
  | "PIK_INTEREST_TIEOUT"
  | "TOTAL_DEBT_CONSOLIDATION"
  | "TOTAL_INTEREST_SUM"
  | "CASH_SWEEP_CAP"
  | "DEBT_EVAL_ERROR";

export type DebtCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface DebtCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface DebtTranchePeriodSummary {
  sheet: string;
  trancheName: string;
  isRevolver: boolean;
  period: string;
  beginningBalance?: number;
  draws?: number;
  pikInterest?: number;
  mandatoryAmort?: number;
  optionalSweep?: number;
  endingBalance?: number;
  commitmentLimit?: number;
  cashInterestRate?: number; // decimal e.g. 0.075
  pikRate?: number; // decimal e.g. 0.04
  cashInterestExpense?: number;
  unusedFee?: number;
  endingRef?: DebtCellRef;
}

export interface DebtAuditCheck {
  id: string;
  kind: DebtCheckKind;
  sheet?: string;
  tranche?: string;
  period?: string;
  title: string;
  status: DebtCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: DebtCellRef[];
}

export interface DebtScheduleSummaryMetrics {
  totalBeginningDebt?: number;
  totalEndingDebt?: number;
  netDebtChange?: number;
  totalCashInterest?: number;
  totalPikInterest?: number;
  totalInterestExpense?: number;
  totalMandatoryAmort?: number;
  totalOptionalSweep?: number;
  effectiveInterestRate?: number; // annualized decimal
  revolverUtilizationPct?: number; // decimal across all revolvers on primary sheet
  trancheCount: number;
}

export interface DebtScheduleAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  periodEvaluated?: string;
  availablePeriods: string[];
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  tranches: DebtTranchePeriodSummary[];
  metrics: DebtScheduleSummaryMetrics;
  checks: DebtAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface DebtScheduleAuditOptions {
  period?: string;
  materiality?: number;
}

type DebtRowRole =
  | "BEGINNING"
  | "DRAWS"
  | "PIK_INTEREST"
  | "MANDATORY_AMORT"
  | "OPTIONAL_SWEEP"
  | "ENDING"
  | "COMMITMENT"
  | "CASH_RATE"
  | "PIK_RATE"
  | "CASH_INTEREST"
  | "UNUSED_FEE"
  | "TOTAL_DEBT"
  | "TOTAL_INTEREST"
  | "CASH_AVAILABLE_FOR_SWEEP";

type GlobalRole = "TOTAL_DEBT" | "TOTAL_INTEREST" | "CASH_AVAILABLE_FOR_SWEEP";

interface PeriodColInfo {
  col: number;
  key: string;
  granularity: "FY" | "Q" | "Y" | "OTHER";
  orderNum: number;
}

interface ExtractedDebtCell {
  value: number;
  ref: DebtCellRef;
}

interface TrancheBlock {
  name: string;
  isRevolver: boolean;
  sheet: string;
  rowsByPeriod: Map<string, Partial<Record<DebtRowRole, ExtractedDebtCell>>>;
  erroredPeriods: Set<string>;
}

interface SheetDebtContext {
  sheetName: string;
  currency: string;
  scaleMult: number;
  tranches: TrancheBlock[];
  globalByPeriod: Map<string, Partial<Record<GlobalRole, ExtractedDebtCell>>>;
  globalErroredByPeriodRole: Set<string>; // `${period}::${role}`
  periodMeta: Map<string, Omit<PeriodColInfo, "col">>;
}

// RT23-04: Explicit debt terminology only — NEVER match bare "sched" (which false-positives PP&E_Schedule / Tax_Schedule!)
const SHEET_DEBT_HINT_RE = /\b(debt|lbo|credit|tranche|revolver|loan|borrow|leverag|financing)\b/i;
const NON_DEBT_SHEET_RE = /\b(pp&e|ppe|depreciation|amortization\s+of\s+intangibles|fixed\s+assets|tax|vesting|cap\s*table|inventory|goodwill|deferred\s+rev|equity\s+roll)\b/i;
const NON_DEBT_ROW_RE = /\b(capex|capital\s+expenditure|depreciation|pp&e|fixed\s+asset|goodwill|intangible|inventory|accounts\s+receivable|retained\s+earnings|deferred\s+revenue|stock[\s-]+based|vesting|shares?)\b/i;

const TRANCHE_HEADER_PATTERNS: Array<{ re: RegExp; isRevolver: boolean }> = [
  { re: /\b(revolver|revolving\s+credit|rcf|credit\s+facility|working\s+capital\s+facility)\b/i, isRevolver: true },
  { re: /\b(term\s+loan\s*[a-d1-3]?|tla|tlb|first[\s-]+lien|1st[\s-]+lien|1l\s+term|second[\s-]+lien|2nd[\s-]+lien|2l\s+term|senior\s+secured|unitranche)\b/i, isRevolver: false },
  { re: /\b(senior\s+notes?|high[\s-]+yield|unsecured\s+notes?|subordinated\s+notes?|mezzanine|mezz\s+debt|pik\s+(?:notes?|toggle|tranche|loan)|seller\s+note|bridge\s+loan|convertible\s+notes?)\b/i, isRevolver: false },
];

// RT23-07: Only exclude rows that are clearly roll-forward / metric lines, NOT tranche titles like "Term Loan B — Floating Rate"!
const EXCLUDE_HEADER_AS_TRANCHE_RE = /\b(beginning|opening|ending|closing|draws?|issuance|amortization|repayment|sweep|prepayment|expense|accrued|commitment|available|excess|total\s+debt|total\s+interest|ratio|ebitda|coverage)\b/i;

function normLabel(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function currencySymbol(currency: string): string {
  if (currency === "EUR") return "€";
  if (currency === "GBP") return "£";
  return "$";
}

function classifyDebtRowRole(rawLabel: string): DebtRowRole | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;
  if (NON_DEBT_ROW_RE.test(s)) return null;

  // RT23-07: Guard TOTAL_DEBT & TOTAL_INTEREST strictly against ratios, service, coverage, income, rate, paydown, etc.!
  if (
    /^(?:total\s+(?:funded\s+|gross\s+)?debt|consolidated\s+total\s+debt|total\s+ending\s+debt)(?:\s*\([^)]*\))?$/.test(s) ||
    (/^(?:total\s+(?:funded\s+|gross\s+)?debt|consolidated\s+total\s+debt|total\s+ending\s+debt)\b/.test(s) &&
      !/(\/|ebitda|ratio|service|paydown|repay|amort|issuance|rate|coverage|to\s+|change|beginning|opening|net\s+of)/.test(s))
  ) {
    return "TOTAL_DEBT";
  }
  if (
    /^(?:total\s+(?:cash\s+and\s+pik\s+|net\s+)?interest(?:\s+expense)?|consolidated\s+interest\s+expense)(?:\s*\([^)]*\))?$/.test(s) ||
    (/^(?:total\s+(?:cash\s+and\s+pik\s+)?interest(?:\s+expense)?|consolidated\s+interest\s+expense)\b/.test(s) &&
      !/(\/|ebitda|ratio|rate|coverage|income|payable|accrued|paid\s+in\s+cash|cash\s+interest\s+expense)/.test(s))
  ) {
    return "TOTAL_INTEREST";
  }
  if (
    /\b(cash\s+available\s+for\s+(?:optional\s+)?(?:debt\s+|prepayment|sweep)|excess\s+cash\s+flow\s+(?:available|for\s+sweep)|fcf\s+available\s+for\s+sweep|available\s+cash\s+for\s+sweep)\b/.test(
      s,
    )
  ) {
    return "CASH_AVAILABLE_FOR_SWEEP";
  }

  // Rates (check BEFORE interest expense; reject ratio/coverage lines!)
  if (/\b(pik\s+(?:interest\s+)?rate|paid[\s-]+in[\s-]+kind\s+rate)\b/.test(s) || (/\bpik\b/.test(s) && /(%|rate|bps)/.test(s))) {
    return "PIK_RATE";
  }
  if (
    /\b(cash\s+interest\s+rate|interest\s+rate|coupon\s+rate|effective\s+rate|all[\s-]+in\s+rate|sofr\s*\+|libor\s*\+)\b/.test(s) &&
    !/expense|accrued|paid|coverage|total\s+interest\s+rate/.test(s)
  ) {
    return "CASH_RATE";
  }

  // RT23-07: Exclude "Available Revolver Commitment" / "Remaining Commitment" / "Unused Commitment" from COMMITMENT!
  if (
    /\b(revolver\s+)?(commitment|credit\s+limit|facility\s+size|facility\s+commitment|max(?:imum)?\s+commitment)\b/.test(s) &&
    !/\b(fee|available|unused|remaining|undrawn)\b/.test(s)
  ) {
    return "COMMITMENT";
  }
  if (/\b(unused|commitment)\s+(?:revolver\s+|facility\s+)?fee\b/.test(s)) {
    return "UNUSED_FEE";
  }

  // Tranche waterfall lines (guard against ratios like "Beginning Debt / EBITDA"!)
  if (
    (/\b(beginning|opening|bop)\b.*\b(balance|debt|principal|revolver|loan|notes?)\b/.test(s) || /^(?:beginning|opening|bop)(?:\s+balance)?$/.test(s)) &&
    !/(\/|ebitda|ratio|coverage)/.test(s)
  ) {
    return "BEGINNING";
  }
  if (
    (/\b(ending|closing|eop)\b.*\b(balance|debt|principal|revolver|loan|notes?)\b/.test(s) || /^(?:ending|closing|eop)(?:\s+balance)?$/.test(s)) &&
    !/(\/|ebitda|ratio|coverage)/.test(s)
  ) {
    return "ENDING";
  }
  // RT23-07: Exclude "PIK Interest Paid in Cash" from capitalized PIK_INTEREST!
  if (/\b(pik\s+interest|paid[\s-]+in[\s-]+kind\s+interest|pik\s+accrual|capitalized\s+pik)\b/.test(s) && !/paid\s+in\s+cash|cash[\s-]+paid/.test(s)) {
    return "PIK_INTEREST";
  }
  if (
    /\b(cash\s+interest(?:\s+expense)?|interest\s+expense(?:\s*\(cash\))?|scheduled\s+interest)\b/.test(s) &&
    !/\bpik\b|total\s+cash\s+interest|coverage|ratio|income/.test(s)
  ) {
    return "CASH_INTEREST";
  }
  if (
    /\b(mandatory\s+(?:amort(?:ization)?|repay(?:ment)?|principal)|scheduled\s+(?:amort(?:ization)?|repay(?:ment)?|principal)|required\s+amort(?:ization)?)\b/.test(
      s,
    )
  ) {
    return "MANDATORY_AMORT";
  }
  if (
    /\b(optional\s+(?:prepay(?:ment)?|repay(?:ment)?|paydown|amort(?:ization)?)|cash\s+sweep|excess\s+cash\s+sweep|voluntary\s+(?:prepay(?:ment)?|repay(?:ment)?)|revolver\s+paydown)\b/.test(
      s,
    )
  ) {
    return "OPTIONAL_SWEEP";
  }
  // RT23-07: Exclude "Borrowing Base", "Borrowing Rate", "Borrowing Cost" from DRAWS!
  if (
    /\b(draws?|drawdown|revolver\s+draw|new\s+(?:debt|issuance|borrowing)|borrowing|additions?)\b/.test(s) &&
    !/paydown|repay|sweep|borrowing\s+(?:base|capacity|limit|rate|cost|fee)/.test(s)
  ) {
    return "DRAWS";
  }

  return null;
}

function detectTrancheHeader(rawLabel: string): { name: string; isRevolver: boolean } | null {
  const s = normLabel(rawLabel);
  if (!s || s.length > 80) return null;
  if (EXCLUDE_HEADER_AS_TRANCHE_RE.test(s)) return null;
  for (const p of TRANCHE_HEADER_PATTERNS) {
    if (p.re.test(s)) {
      return { name: s.replace(/:$/, "").trim(), isRevolver: p.isRevolver };
    }
  }
  return null;
}

function parsePeriodHeader(raw: string): Omit<PeriodColInfo, "col"> | null {
  const s = normLabel(raw);
  if (!s || s.length > 32) return null;
  // RT23-20: Support Q1 25E, 1Q25, Q1-2025, 2025 Q1, FY25E, Year 1, etc.!
  const qm =
    /^Q([1-4])[\s\-/]*(?:FY)?['’]?(\d{2,4})[AEFP]?$/i.exec(s) ??
    /^([1-4])Q[\s\-/]*['’]?(\d{2,4})[AEFP]?$/i.exec(s) ??
    /^(?:FY)?['’]?(\d{2,4})[\s\-/]*Q([1-4])[AEFP]?$/i.exec(s);
  if (qm) {
    const qFirst = /^Q|^[1-4]Q/i.test(s);
    const q = Number.parseInt(qFirst ? qm[1]! : qm[2]!, 10);
    const yrRaw = Number.parseInt(qFirst ? qm[2]! : qm[1]!, 10);
    const yr = yrRaw < 100 ? 2000 + yrRaw : yrRaw;
    return { key: `Q${q} ${yr}`, granularity: "Q", orderNum: yr * 4 + q };
  }
  const fym = /^(?:FY|CY|F)?\s*['’]?(\d{4})[AEFP]?$/i.exec(s) ?? /^FY\s*['’]?(\d{2})[AEFP]?$/i.exec(s);
  if (fym) {
    const yrRaw = Number.parseInt(fym[1]!, 10);
    const yr = yrRaw < 100 ? 2000 + yrRaw : yrRaw;
    if (yr >= 1990 && yr <= 2100) {
      return { key: `FY ${yr}`, granularity: "FY", orderNum: yr };
    }
  }
  const ym = /^(?:Year|Yr|Y)\s*(\d{1,2})[AEFP]?$/i.exec(s);
  if (ym) {
    const yIdx = Number.parseInt(ym[1]!, 10);
    return { key: `Year ${yIdx}`, granularity: "Y", orderNum: yIdx };
  }
  return null;
}

function detectSheetScaleMultiplier(sheetText: string): number {
  const lower = sheetText.toLowerCase();
  if (/\(\s*(?:usd|eur|gbp|\$|€|£)?\s*(?:in\s+billions|bn|b)\b|\bin\s+billions\b/.test(lower)) return 1_000_000_000;
  if (/\(\s*(?:usd|eur|gbp|\$|€|£)?\s*(?:in\s+millions|mm|m)\b|\bin\s+millions\b/.test(lower)) return 1_000_000;
  if (/\(\s*(?:usd|eur|gbp|\$|€|£)?\s*(?:in\s+thousands|000'?s?|k)\b|\bin\s+thousands\b/.test(lower)) return 1_000;
  return 1;
}

function detectSheetCurrency(sheetText: string): string {
  if (/\bEUR\b|€/.test(sheetText)) return "EUR";
  if (/\bGBP\b|£/.test(sheetText)) return "GBP";
  return "USD";
}

function formatMoneyShort(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const sign = val < 0 ? "-" : "";
  const a = Math.abs(val);
  if (a >= 1_000_000_000) return `${sign}${sym}${(a / 1_000_000_000).toFixed(2)}B`;
  if (a >= 1_000_000) return `${sign}${sym}${(a / 1_000_000).toFixed(2)}M`;
  if (a >= 1_000) return `${sign}${sym}${(a / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${a.toFixed(2)}`;
}

function formatPct(dec: number): string {
  return `${(dec * 100).toFixed(2)}%`;
}

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!)$/.test(v.trim())) {
    return v.trim();
  }
  return null;
}

// RT23-17: Check explicit `bps` in label first, then `%` numFmt, then `(%)` label convention!
function normalizeRateDecimal(raw: number, numFmt?: string, labelText?: string): number {
  const lbl = (labelText ?? "").toLowerCase();
  if (/\bbps\b|basis\s+points/.test(lbl)) return raw / 10_000;
  if (numFmt && numFmt.includes("%")) return raw;
  if (/\(%\)|%\s*$/.test(lbl)) {
    // Label says "(%)" without Excel % format: numbers >= 0.35 (e.g. 0.50%, 6.5%) are percentage points; tiny decimals < 0.35 could be decimal
    return Math.abs(raw) >= 0.35 ? raw / 100 : raw;
  }
  if (Math.abs(raw) <= 0.5) return raw; // Clearly decimal rate (<= 50% annual interest rate)
  if (Math.abs(raw) <= 100) return raw / 100;
  return raw / 10_000;
}

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

function buildRowGrid(sheet: XlsxWorkbookModel["sheets"][number]): Map<number, Map<number, NonNullable<ReturnType<typeof sheet.cells.get>>>> {
  const rows = new Map<number, Map<number, NonNullable<ReturnType<typeof sheet.cells.get>>>>();
  for (const cell of sheet.cells.values()) {
    let rowMap = rows.get(cell.row);
    if (!rowMap) {
      rowMap = new Map();
      rows.set(cell.row, rowMap);
    }
    rowMap.set(cell.col, cell);
  }
  return rows;
}

/**
 * Execute the Crossfoot v3.3.0 Institutional LBO / Debt Schedule, PIK Interest, Cash Sweep
 * & Credit Revolver Waterfall Audit Engine (Round 23 Hardened).
 */
export function runDebtScheduleAudit(
  input: {
    xlsxModel?: XlsxWorkbookModel;
    pdfModel?: PdfExtractionResult;
  },
  opts?: DebtScheduleAuditOptions,
): DebtScheduleAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "debt_schedule";
  const warnings: string[] = [];
  const checks: DebtAuditCheck[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<DebtAuditCheck, "id">) => {
    checks.push({ id: `DEBT-${checkSeq++}`, ...c });
  };

  let customMateriality: number | undefined;
  if (opts?.materiality !== undefined) {
    if (typeof opts.materiality === "number" && Number.isFinite(opts.materiality) && opts.materiality >= 0) {
      customMateriality = opts.materiality;
    } else {
      warnings.push(`Ignoring invalid materiality (${String(opts.materiality)}); using default tolerance.`);
    }
  }

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      availablePeriods: [],
      currency: "USD",
      overallStatus: "INCOMPLETE",
      tranches: [],
      metrics: { trancheCount: 0 },
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Excel workbook loaded for LBO / Debt Schedule audit."],
    };
  }

  // Prioritize debt-hinted sheets; skip explicitly non-debt sheets (PP&E, Tax, Depreciation, Cap Table, Vesting) (RT23-04!)
  const orderedSheets = [...wb.sheets]
    .filter((s) => !NON_DEBT_SHEET_RE.test(s.name) || SHEET_DEBT_HINT_RE.test(s.name))
    .sort((a, b) => {
      const ah = SHEET_DEBT_HINT_RE.test(a.name) ? 0 : 1;
      const bh = SHEET_DEBT_HINT_RE.test(b.name) ? 0 : 1;
      return ah - bh;
    });

  // RT23-05: Parse & store every debt sheet independently so sheets NEVER cross-contaminate tranches, totals, scales, or currencies!
  const sheetContexts: SheetDebtContext[] = [];

  for (const sheet of orderedSheets) {
    const rowGrid = buildRowGrid(sheet);
    const sortedRows = [...rowGrid.keys()].sort((a, b) => a - b);
    if (sortedRows.length === 0) continue;

    // Collect top banner text (up to row 10 — RT23-20!) for scale & currency detection strictly for THIS sheet
    let bannerText = sheet.name + " ";
    for (const r of sortedRows.slice(0, 10)) {
      const rm = rowGrid.get(r)!;
      for (const cell of rm.values()) {
        if (typeof cell.evaluatedValue === "string") bannerText += " " + cell.evaluatedValue;
        else if (typeof cell.cachedValue === "string") bannerText += " " + cell.cachedValue;
      }
    }
    const scaleMult = detectSheetScaleMultiplier(bannerText);
    const sheetCurrency = detectSheetCurrency(bannerText);

    // Detect period header row (supporting numeric evaluatedValue OR cachedValue years — RT23-20!)
    let periodCols: PeriodColInfo[] = [];
    for (const r of sortedRows.slice(0, 12)) {
      const rm = rowGrid.get(r)!;
      const found: PeriodColInfo[] = [];
      for (const [col, cell] of [...rm.entries()].sort((a, b) => a[0] - b[0])) {
        const rawNumYear =
          typeof cell.evaluatedValue === "number"
            ? cell.evaluatedValue
            : typeof cell.cachedValue === "number"
              ? cell.cachedValue
              : undefined;
        const raw =
          typeof cell.evaluatedValue === "string"
            ? cell.evaluatedValue
            : rawNumYear !== undefined && Number.isInteger(rawNumYear) && rawNumYear >= 1995 && rawNumYear <= 2099
              ? String(rawNumYear)
              : typeof cell.cachedValue === "string"
                ? cell.cachedValue
                : "";
        const parsed = parsePeriodHeader(raw);
        if (parsed) found.push({ col, ...parsed });
      }
      if (found.length > periodCols.length) periodCols = found;
    }

    const isDebtNamedSheet = SHEET_DEBT_HINT_RE.test(sheet.name);
    if (periodCols.length === 0 && isDebtNamedSheet) {
      const colCounts = new Map<number, number>();
      for (const r of sortedRows) {
        for (const [col, cell] of rowGrid.get(r)!) {
          if (col > 1 && (typeof cell.evaluatedValue === "number" || typeof cell.cachedValue === "number")) {
            colCounts.set(col, (colCounts.get(col) ?? 0) + 1);
          }
        }
      }
      const bestCol = [...colCounts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0];
      if (bestCol) periodCols = [{ col: bestCol, key: "Current Period", granularity: "OTHER", orderNum: 1 }];
    }
    if (periodCols.length === 0) continue;

    // RT23-04: Pre-scan sheet to verify genuine debt evidence (debt-named sheet OR explicit tranche header OR debt-specific row role!)
    const firstPeriodCol = Math.min(...periodCols.map((p) => p.col));
    const extractRowLabel = (rm: Map<number, NonNullable<ReturnType<typeof sheet.cells.get>>>): string => {
      // RT23-20: Skip purely numeric index columns like Col A = "1", "2" to find the actual descriptive label!
      let fallback = "";
      for (let c = 1; c < firstPeriodCol; c++) {
        const cell = rm.get(c);
        const txt = typeof cell?.evaluatedValue === "string" ? cell.evaluatedValue : typeof cell?.cachedValue === "string" ? cell.cachedValue : "";
        const clean = normLabel(txt);
        if (!clean) continue;
        if (!/^\d+(?:\.\d+)?$/.test(clean)) return clean;
        if (!fallback) fallback = clean;
      }
      return fallback;
    };

    let hasDebtEvidence = isDebtNamedSheet;
    if (!hasDebtEvidence) {
      for (const r of sortedRows) {
        const lbl = extractRowLabel(rowGrid.get(r)!);
        if (!lbl) continue;
        if (detectTrancheHeader(lbl)) {
          hasDebtEvidence = true;
          break;
        }
        const role = classifyDebtRowRole(lbl);
        if (
          role === "COMMITMENT" ||
          role === "MANDATORY_AMORT" ||
          role === "OPTIONAL_SWEEP" ||
          role === "PIK_INTEREST" ||
          role === "PIK_RATE" ||
          role === "CASH_RATE" ||
          role === "TOTAL_DEBT" ||
          role === "CASH_AVAILABLE_FOR_SWEEP" ||
          ((role === "BEGINNING" || role === "ENDING") && /\b(debt|revolver|loan|notes?|principal)\b/i.test(lbl))
        ) {
          hasDebtEvidence = true;
          break;
        }
      }
    }
    if (!hasDebtEvidence) continue;

    const sheetTranches: TrancheBlock[] = [];
    const sheetGlobalByPeriod = new Map<string, Partial<Record<GlobalRole, ExtractedDebtCell>>>();
    const sheetGlobalErrored = new Set<string>();
    const sheetPeriodMeta = new Map<string, Omit<PeriodColInfo, "col">>();
    for (const pc of periodCols) {
      if (!sheetPeriodMeta.has(pc.key)) {
        sheetPeriodMeta.set(pc.key, { key: pc.key, granularity: pc.granularity, orderNum: pc.orderNum });
      }
    }

    let currentTranche: TrancheBlock | null = null;
    const ensureTranche = (name: string, isRevolver: boolean): TrancheBlock => {
      const existing = sheetTranches.find((t) => t.name.toLowerCase() === name.toLowerCase());
      if (existing) return existing;
      const tb: TrancheBlock = { name, isRevolver, sheet: sheet.name, rowsByPeriod: new Map(), erroredPeriods: new Set() };
      sheetTranches.push(tb);
      return tb;
    };

    for (const r of sortedRows) {
      const rm = rowGrid.get(r)!;
      const labelText = extractRowLabel(rm);
      if (!labelText) continue;

      const role = classifyDebtRowRole(labelText);
      if (!role) {
        const header = detectTrancheHeader(labelText);
        if (header) {
          currentTranche = ensureTranche(header.name, header.isRevolver);
        }
        continue;
      }

      const isGlobalRole = role === "TOTAL_DEBT" || role === "TOTAL_INTEREST" || role === "CASH_AVAILABLE_FOR_SWEEP";
      // RT23-06: Clear targetTranche for global consolidated rows so global errors NEVER blame or silence the last tranche!
      let targetTranche: TrancheBlock | null = isGlobalRole ? null : currentTranche;
      if (!isGlobalRole) {
        for (const p of TRANCHE_HEADER_PATTERNS) {
          const m = p.re.exec(labelText);
          if (m) {
            const matchedName = m[0]!.trim();
            if (
              currentTranche &&
              ((p.isRevolver && currentTranche.isRevolver) ||
                currentTranche.name.toLowerCase().includes(matchedName.toLowerCase()) ||
                matchedName.toLowerCase().includes(currentTranche.name.toLowerCase()))
            ) {
              targetTranche = currentTranche;
            } else {
              targetTranche = ensureTranche(matchedName, p.isRevolver);
            }
            break;
          }
        }
        if (!targetTranche) {
          if (isDebtNamedSheet || role === "BEGINNING" || role === "ENDING") {
            targetTranche = ensureTranche("Debt Facility", /revolver/i.test(labelText));
            currentTranche = targetTranche;
          } else {
            continue;
          }
        }
      }

      for (const pc of periodCols) {
        const cell = rm.get(pc.col);
        if (!cell) continue;
        const ref: DebtCellRef = { sheet: sheet.name, address: cell.address, label: labelText };
        const errCode =
          cell.staleCheckStatus === "EVAL_ERROR" || cell.rawType === "error"
            ? (typeof cell.evaluatedValue === "string"
                ? cell.evaluatedValue
                : typeof cell.cachedValue === "string"
                  ? cell.cachedValue
                  : "#ERROR!")
            : isErrorVal(cell.evaluatedValue) ?? isErrorVal(cell.cachedValue);

        if (errCode) {
          pushCheck({
            kind: "DEBT_EVAL_ERROR",
            sheet: sheet.name,
            tranche: targetTranche?.name,
            period: pc.key,
            title: `Formula Error on ${labelText} (${pc.key})`,
            status: "FAIL",
            severity: "RED",
            detail: `Cell ${sheet.name}!${cell.address} evaluated to ${errCode}; dependent debt checks halted for this ${isGlobalRole ? "consolidated line" : "tranche/period"}.`,
            refs: [ref],
          });
          if (isGlobalRole) {
            sheetGlobalErrored.add(`${pc.key}::${role}`);
          } else if (targetTranche) {
            targetTranche.erroredPeriods.add(pc.key);
          }
          continue;
        }

        const rawNum =
          typeof cell.evaluatedValue === "number"
            ? cell.evaluatedValue
            : typeof cell.cachedValue === "number"
              ? cell.cachedValue
              : undefined;
        if (rawNum === undefined || !Number.isFinite(rawNum)) continue;

        const isRate = role === "CASH_RATE" || role === "PIK_RATE";
        const scaledVal = isRate
          ? normalizeRateDecimal(rawNum, cell.isPercentFmt ? "%" : cell.numFmt, labelText)
          : rawNum * scaleMult;
        const extracted: ExtractedDebtCell = { value: scaledVal, ref };

        if (isGlobalRole) {
          let gp = sheetGlobalByPeriod.get(pc.key);
          if (!gp) {
            gp = {};
            sheetGlobalByPeriod.set(pc.key, gp);
          }
          if (!gp[role]) gp[role] = extracted;
        } else if (targetTranche) {
          let pr = targetTranche.rowsByPeriod.get(pc.key);
          if (!pr) {
            pr = {};
            targetTranche.rowsByPeriod.set(pc.key, pr);
          }
          if (!pr[role]) pr[role] = extracted;
        }
      }
    }

    const validSheetTranches = sheetTranches.filter((t) => {
      for (const pMap of t.rowsByPeriod.values()) {
        if (pMap.BEGINNING || pMap.ENDING) return true;
      }
      return false;
    });

    if (validSheetTranches.length > 0) {
      sheetContexts.push({
        sheetName: sheet.name,
        currency: sheetCurrency,
        scaleMult,
        tranches: validSheetTranches,
        globalByPeriod: sheetGlobalByPeriod,
        globalErroredByPeriodRole: sheetGlobalErrored,
        periodMeta: sheetPeriodMeta,
      });
    }
  }

  // Aggregate available periods across valid debt sheets
  const allPeriodMeta = new Map<string, Omit<PeriodColInfo, "col">>();
  for (const sc of sheetContexts) {
    for (const [k, v] of sc.periodMeta) {
      if (!allPeriodMeta.has(k)) allPeriodMeta.set(k, v);
    }
  }
  const sortedAllPeriods = [...allPeriodMeta.values()].sort((a, b) => a.orderNum - b.orderNum);
  const availablePeriods = sortedAllPeriods.map((p) => p.key);
  const primaryCurrency = sheetContexts[0]?.currency ?? "USD";

  if (sheetContexts.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      availablePeriods,
      currency: primaryCurrency,
      overallStatus: "INCOMPLETE",
      tranches: [],
      metrics: { trancheCount: 0 },
      checks,
      passCount: checks.filter((c) => c.status === "PASS").length,
      warningCount: checks.filter((c) => c.status === "WARNING").length,
      failCount: checks.filter((c) => c.status === "FAIL").length,
      warnings: [...warnings, "No LBO / Debt Schedule tranche roll-forward rows detected in workbook."],
    };
  }

  let requestedPeriodKey: string | undefined;
  let periodEvaluated = availablePeriods[availablePeriods.length - 1];
  if (opts?.period) {
    const req = parsePeriodHeader(opts.period)?.key ?? opts.period.trim();
    const matched = availablePeriods.find((p) => p.toLowerCase() === req.toLowerCase());
    if (matched) {
      requestedPeriodKey = matched;
      periodEvaluated = matched;
    } else {
      warnings.push(`Requested period "${opts.period}" not found (available: ${availablePeriods.join(", ")}); auditing all periods.`);
    }
  }

  // RT23-20: Tighter institutional tolerances (0.01% roll-forward, 0.25% interest; never suppress $90K/$600K breaks!)
  const tolFor = (scaleVal: number): number => {
    if (customMateriality !== undefined) return Math.max(customMateriality, 1e-6);
    return Math.max(1.0, Math.abs(scaleVal) * 0.0001);
  };

  const summaries: DebtTranchePeriodSummary[] = [];

  // Audit each debt-schedule sheet STRICTLY INDEPENDENTLY (RT23-05!)
  for (const sc of sheetContexts) {
    const cur = sc.currency;
    const sym = currencySymbol(cur);
    const sheetPeriodsSorted = [...sc.periodMeta.values()].sort((a, b) => a.orderNum - b.orderNum);
    const sheetEvalPeriods = requestedPeriodKey
      ? sheetPeriodsSorted.filter((p) => p.key === requestedPeriodKey)
      : sheetPeriodsSorted;

    for (const tranche of sc.tranches) {
      for (const pMeta of sheetEvalPeriods) {
        const pKey = pMeta.key;
        const pMap = tranche.rowsByPeriod.get(pKey);
        if (!pMap) continue;

        summaries.push({
          sheet: sc.sheetName,
          trancheName: tranche.name,
          isRevolver: tranche.isRevolver,
          period: pKey,
          beginningBalance: pMap.BEGINNING?.value,
          draws: pMap.DRAWS?.value,
          pikInterest: pMap.PIK_INTEREST?.value,
          mandatoryAmort: pMap.MANDATORY_AMORT?.value,
          optionalSweep: pMap.OPTIONAL_SWEEP?.value,
          endingBalance: pMap.ENDING?.value,
          commitmentLimit: pMap.COMMITMENT?.value,
          cashInterestRate: pMap.CASH_RATE?.value,
          pikRate: pMap.PIK_RATE?.value,
          cashInterestExpense: pMap.CASH_INTEREST?.value,
          unusedFee: pMap.UNUSED_FEE?.value,
          endingRef: pMap.ENDING?.ref,
        });

        if (tranche.erroredPeriods.has(pKey)) continue;

        // RT23-03: Period fraction for quarterly vs annual interest rate proration!
        const periodFraction = pMeta.granularity === "Q" ? 0.25 : 1.0;

        // 1a. Negative Ending Debt Guard (RT23-16: currency-aware symbol!)
        if (pMap.ENDING) {
          const endVal = pMap.ENDING.value;
          const negTol = Math.max(0.01, customMateriality ?? 0.01);
          if (endVal < -negTol) {
            pushCheck({
              kind: "DEBT_NON_NEGATIVE",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Non-Negative Balance (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: 0,
              actualValue: endVal,
              formattedExpected: `>= ${sym}0.00`,
              formattedActual: formatMoneyShort(endVal, cur),
              detail: `${tranche.name} Ending Balance is negative (${formatMoneyShort(endVal, cur)}) — indicates over-repayment / uncapped cash sweep formula (missing MIN(Balance, Cash Available)).`,
              refs: [pMap.ENDING.ref],
            });
          } else {
            pushCheck({
              kind: "DEBT_NON_NEGATIVE",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Non-Negative Balance (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: 0,
              actualValue: endVal,
              formattedExpected: `>= ${sym}0.00`,
              formattedActual: formatMoneyShort(endVal, cur),
              detail: `${tranche.name} Ending Balance (${formatMoneyShort(endVal, cur)}) is non-negative.`,
              refs: [pMap.ENDING.ref],
            });
          }
        }

        // 1b. Revolver Commitment Limit Cap
        if (pMap.ENDING && pMap.COMMITMENT) {
          const endVal = pMap.ENDING.value;
          const capVal = pMap.COMMITMENT.value;
          const tol = tolFor(capVal);
          if (endVal > capVal + tol) {
            pushCheck({
              kind: "REVOLVER_COMMITMENT_CAP",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Commitment Limit (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: capVal,
              actualValue: endVal,
              formattedExpected: `<= ${formatMoneyShort(capVal, cur)}`,
              formattedActual: formatMoneyShort(endVal, cur),
              detail: `${tranche.name} Ending Balance (${formatMoneyShort(endVal, cur)}) exceeds credit facility commitment (${formatMoneyShort(capVal, cur)}) by ${formatMoneyShort(endVal - capVal, cur)}.`,
              refs: [pMap.ENDING.ref, pMap.COMMITMENT.ref],
            });
          } else {
            pushCheck({
              kind: "REVOLVER_COMMITMENT_CAP",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Commitment Limit (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: capVal,
              actualValue: endVal,
              formattedExpected: `<= ${formatMoneyShort(capVal, cur)}`,
              formattedActual: formatMoneyShort(endVal, cur),
              detail: `${tranche.name} Ending Balance (${formatMoneyShort(endVal, cur)}) stays within commitment limit (${formatMoneyShort(capVal, cur)}).`,
              refs: [pMap.ENDING.ref, pMap.COMMITMENT.ref],
            });
          }
        }

        // 1c. Debt Roll-Forward Waterfall Proof
        if (pMap.BEGINNING && pMap.ENDING) {
          const beg = pMap.BEGINNING.value;
          const draws = pMap.DRAWS?.value ?? 0;
          const pik = Math.abs(pMap.PIK_INTEREST?.value ?? 0);
          const mandMag = Math.abs(pMap.MANDATORY_AMORT?.value ?? 0);
          const sweepMag = Math.abs(pMap.OPTIONAL_SWEEP?.value ?? 0);
          const expectedEnd = beg + draws + pik - mandMag - sweepMag;
          const actualEnd = pMap.ENDING.value;
          const diff = actualEnd - expectedEnd;
          const tol = tolFor(Math.max(Math.abs(beg), Math.abs(actualEnd)));
          const refs = [pMap.BEGINNING.ref, pMap.DRAWS?.ref, pMap.PIK_INTEREST?.ref, pMap.MANDATORY_AMORT?.ref, pMap.OPTIONAL_SWEEP?.ref, pMap.ENDING.ref].filter(
            (x): x is DebtCellRef => Boolean(x),
          );

          if (Math.abs(diff) <= tol) {
            pushCheck({
              kind: "DEBT_ROLLFORWARD_WATERFALL",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Roll-Forward Waterfall (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: expectedEnd,
              actualValue: actualEnd,
              formattedExpected: formatMoneyShort(expectedEnd, cur),
              formattedActual: formatMoneyShort(actualEnd, cur),
              detail: `Beginning (${formatMoneyShort(beg, cur)}) + Draws (${formatMoneyShort(draws, cur)}) + PIK (${formatMoneyShort(pik, cur)}) - Mandatory (${formatMoneyShort(mandMag, cur)}) - Sweep (${formatMoneyShort(sweepMag, cur)}) = ${formatMoneyShort(expectedEnd, cur)} ties to Ending Balance.`,
              refs,
            });
          } else {
            const withoutPik = beg + draws - mandMag - sweepMag;
            const missedPik = pik > tol && Math.abs(actualEnd - withoutPik) <= tol;
            pushCheck({
              kind: "DEBT_ROLLFORWARD_WATERFALL",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Roll-Forward Waterfall (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: expectedEnd,
              actualValue: actualEnd,
              formattedExpected: formatMoneyShort(expectedEnd, cur),
              formattedActual: formatMoneyShort(actualEnd, cur),
              detail: missedPik
                ? `UNCAPITALIZED PIK INTEREST DETECTED: Ending Debt (${formatMoneyShort(actualEnd, cur)}) equals Beg + Draws - Repayments (${formatMoneyShort(withoutPik, cur)}) and omitted ${formatMoneyShort(pik, cur)} of PIK interest!`
                : `Roll-forward break of ${formatMoneyShort(diff, cur)}: expected ${formatMoneyShort(expectedEnd, cur)} vs reported Ending Debt ${formatMoneyShort(actualEnd, cur)}.`,
              refs,
            });
          }
        }

        // 1d. Cash Interest Expense Rate Tie-Out (RT23-03 quarterly proration + RT23-20 tighter 0.25% tol!)
        if (pMap.CASH_INTEREST && pMap.CASH_RATE && pMap.BEGINNING) {
          const rate = pMap.CASH_RATE.value;
          const beg = pMap.BEGINNING.value;
          const end = pMap.ENDING?.value ?? beg;
          const avgBal = (beg + end) / 2;
          const expBeg = beg * rate * periodFraction;
          const expAvg = avgBal * rate * periodFraction;
          const actualInt = Math.abs(pMap.CASH_INTEREST.value);
          const diffBeg = Math.abs(actualInt - expBeg);
          const diffAvg = Math.abs(actualInt - expAvg);
          const bestExp = diffAvg <= diffBeg ? expAvg : expBeg;
          const bestDiff = Math.min(diffBeg, diffAvg);
          const bestConv = diffAvg <= diffBeg ? "Average Balance" : "Beginning Balance";
          const periodSuffix = periodFraction === 0.25 ? " × 1/4 (quarterly)" : "";
          const tol =
            customMateriality !== undefined
              ? Math.max(customMateriality, 1e-6)
              : Math.max(1.0, Math.abs(bestExp) * 0.0025);
          const refs = [pMap.CASH_INTEREST.ref, pMap.CASH_RATE.ref, pMap.BEGINNING.ref, pMap.ENDING?.ref].filter(
            (x): x is DebtCellRef => Boolean(x),
          );

          if (bestDiff <= tol) {
            pushCheck({
              kind: "CASH_INTEREST_TIEOUT",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Cash Interest Tie-Out (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: bestExp,
              actualValue: actualInt,
              formattedExpected: formatMoneyShort(bestExp, cur),
              formattedActual: formatMoneyShort(actualInt, cur),
              detail: `Cash Interest (${formatMoneyShort(actualInt, cur)}) ties to ${bestConv} × ${formatPct(rate)}${periodSuffix} (${formatMoneyShort(bestExp, cur)}).`,
              refs,
            });
          } else {
            pushCheck({
              kind: "CASH_INTEREST_TIEOUT",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} Cash Interest Tie-Out (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: bestExp,
              actualValue: actualInt,
              formattedExpected: formatMoneyShort(bestExp, cur),
              formattedActual: formatMoneyShort(actualInt, cur),
              detail: `Cash Interest (${formatMoneyShort(actualInt, cur)}) disagrees with both Beginning-Balance (${formatMoneyShort(expBeg, cur)}) and Average-Balance (${formatMoneyShort(expAvg, cur)}) at ${formatPct(rate)}${periodSuffix}.`,
              refs,
            });
          }
        }

        // 1e. PIK Interest Rate Tie-Out (RT23-03 quarterly proration + RT23-20 accurate convention message & ENDING ref!)
        if (pMap.PIK_INTEREST && pMap.PIK_RATE && pMap.BEGINNING) {
          const rate = pMap.PIK_RATE.value;
          const beg = pMap.BEGINNING.value;
          const end = pMap.ENDING?.value ?? beg;
          const expBeg = beg * rate * periodFraction;
          const expAvg = ((beg + end) / 2) * rate * periodFraction;
          const actualPik = Math.abs(pMap.PIK_INTEREST.value);
          const diffBeg = Math.abs(actualPik - expBeg);
          const diffAvg = Math.abs(actualPik - expAvg);
          const bestExp = diffBeg <= diffAvg ? expBeg : expAvg;
          const bestDiff = Math.min(diffBeg, diffAvg);
          const bestConv = diffBeg <= diffAvg ? "Beginning Balance" : "Average Balance";
          const periodSuffix = periodFraction === 0.25 ? " × 1/4 (quarterly)" : "";
          const tol =
            customMateriality !== undefined
              ? Math.max(customMateriality, 1e-6)
              : Math.max(1.0, Math.abs(bestExp) * 0.0025);
          const refs = [pMap.PIK_INTEREST.ref, pMap.PIK_RATE.ref, pMap.BEGINNING.ref, pMap.ENDING?.ref].filter(
            (x): x is DebtCellRef => Boolean(x),
          );

          if (bestDiff <= tol) {
            pushCheck({
              kind: "PIK_INTEREST_TIEOUT",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} PIK Interest Tie-Out (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: bestExp,
              actualValue: actualPik,
              formattedExpected: formatMoneyShort(bestExp, cur),
              formattedActual: formatMoneyShort(actualPik, cur),
              detail: `PIK Interest (${formatMoneyShort(actualPik, cur)}) ties to ${bestConv} × ${formatPct(rate)}${periodSuffix} (${formatMoneyShort(bestExp, cur)}).`,
              refs,
            });
          } else {
            pushCheck({
              kind: "PIK_INTEREST_TIEOUT",
              sheet: sc.sheetName,
              tranche: tranche.name,
              period: pKey,
              title: `${tranche.name} PIK Interest Tie-Out (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: bestExp,
              actualValue: actualPik,
              formattedExpected: formatMoneyShort(bestExp, cur),
              formattedActual: formatMoneyShort(actualPik, cur),
              detail: `PIK Interest (${formatMoneyShort(actualPik, cur)}) disagrees with both Beginning-Balance (${formatMoneyShort(expBeg, cur)}) and Average-Balance (${formatMoneyShort(expAvg, cur)}) at ${formatPct(rate)}${periodSuffix}.`,
              refs,
            });
          }
        }
      }

      // 2. Same-Granularity Inter-Period Continuity on THIS sheet: Beginning(t) === Ending(t-1)
      for (let i = 1; i < sheetPeriodsSorted.length; i++) {
        const prevMeta = sheetPeriodsSorted[i - 1]!;
        const currMeta = sheetPeriodsSorted[i]!;
        if (prevMeta.granularity !== currMeta.granularity) continue;
        if (currMeta.granularity !== "OTHER" && currMeta.orderNum - prevMeta.orderNum !== 1) continue;
        if (requestedPeriodKey && currMeta.key !== requestedPeriodKey) continue;
        if (tranche.erroredPeriods.has(prevMeta.key) || tranche.erroredPeriods.has(currMeta.key)) continue;

        const prevEnd = tranche.rowsByPeriod.get(prevMeta.key)?.ENDING;
        const currBeg = tranche.rowsByPeriod.get(currMeta.key)?.BEGINNING;
        if (!prevEnd || !currBeg) continue;

        const diff = currBeg.value - prevEnd.value;
        const tol = tolFor(Math.max(Math.abs(prevEnd.value), Math.abs(currBeg.value)));
        if (Math.abs(diff) <= tol) {
          pushCheck({
            kind: "DEBT_PERIOD_CONTINUITY",
            sheet: sc.sheetName,
            tranche: tranche.name,
            period: `${prevMeta.key} -> ${currMeta.key}`,
            title: `${tranche.name} Carryforward (${prevMeta.key} → ${currMeta.key})`,
            status: "PASS",
            severity: "GREEN",
            expectedValue: prevEnd.value,
            actualValue: currBeg.value,
            formattedExpected: formatMoneyShort(prevEnd.value, cur),
            formattedActual: formatMoneyShort(currBeg.value, cur),
            detail: `${currMeta.key} Beginning Balance (${formatMoneyShort(currBeg.value, cur)}) ties exactly to ${prevMeta.key} Ending Balance.`,
            refs: [prevEnd.ref, currBeg.ref],
          });
        } else {
          pushCheck({
            kind: "DEBT_PERIOD_CONTINUITY",
            sheet: sc.sheetName,
            tranche: tranche.name,
            period: `${prevMeta.key} -> ${currMeta.key}`,
            title: `${tranche.name} Carryforward (${prevMeta.key} → ${currMeta.key})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: prevEnd.value,
            actualValue: currBeg.value,
            formattedExpected: formatMoneyShort(prevEnd.value, cur),
            formattedActual: formatMoneyShort(currBeg.value, cur),
            detail: `${currMeta.key} Beginning Balance (${formatMoneyShort(currBeg.value, cur)}) breaks continuity with ${prevMeta.key} Ending Balance (${formatMoneyShort(prevEnd.value, cur)}) by ${formatMoneyShort(diff, cur)}.`,
            refs: [prevEnd.ref, currBeg.ref],
          });
        }
      }
    }

    // 3. Per-Sheet Consolidated Multi-Tranche Checks (RT23-05 & RT23-06!)
    for (const pMeta of sheetEvalPeriods) {
      const pKey = pMeta.key;
      const gp = sc.globalByPeriod.get(pKey);
      const anyTrancheError = sc.tranches.some((t) => t.erroredPeriods.has(pKey));

      // 3a. Total Debt Consolidation
      if (gp?.TOTAL_DEBT && !anyTrancheError && !sc.globalErroredByPeriodRole.has(`${pKey}::TOTAL_DEBT`)) {
        let sumEnd = 0;
        let countEnd = 0;
        const refs: DebtCellRef[] = [gp.TOTAL_DEBT.ref];
        for (const t of sc.tranches) {
          const end = t.rowsByPeriod.get(pKey)?.ENDING;
          if (end) {
            sumEnd += end.value;
            countEnd++;
            refs.push(end.ref);
          }
        }
        if (countEnd > 0) {
          const diff = gp.TOTAL_DEBT.value - sumEnd;
          const tol = tolFor(Math.max(Math.abs(sumEnd), Math.abs(gp.TOTAL_DEBT.value)));
          if (Math.abs(diff) <= tol) {
            pushCheck({
              kind: "TOTAL_DEBT_CONSOLIDATION",
              sheet: sc.sheetName,
              period: pKey,
              title: `Total Debt Consolidation (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: sumEnd,
              actualValue: gp.TOTAL_DEBT.value,
              formattedExpected: formatMoneyShort(sumEnd, cur),
              formattedActual: formatMoneyShort(gp.TOTAL_DEBT.value, cur),
              detail: `Sum of ${countEnd} debt tranche ending balances on ${sc.sheetName} (${formatMoneyShort(sumEnd, cur)}) ties to Reported Total Debt.`,
              refs,
            });
          } else {
            pushCheck({
              kind: "TOTAL_DEBT_CONSOLIDATION",
              sheet: sc.sheetName,
              period: pKey,
              title: `Total Debt Consolidation (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: sumEnd,
              actualValue: gp.TOTAL_DEBT.value,
              formattedExpected: formatMoneyShort(sumEnd, cur),
              formattedActual: formatMoneyShort(gp.TOTAL_DEBT.value, cur),
              detail: `Reported Total Debt (${formatMoneyShort(gp.TOTAL_DEBT.value, cur)}) diverges from sum of ${countEnd} tranches on ${sc.sheetName} (${formatMoneyShort(sumEnd, cur)}) by ${formatMoneyShort(diff, cur)}.`,
              refs,
            });
          }
        }
      }

      // 3b. Total Interest Expense Consolidation
      if (gp?.TOTAL_INTEREST && !anyTrancheError && !sc.globalErroredByPeriodRole.has(`${pKey}::TOTAL_INTEREST`)) {
        let sumInt = 0;
        let countInt = 0;
        const refs: DebtCellRef[] = [gp.TOTAL_INTEREST.ref];
        for (const t of sc.tranches) {
          const pm = t.rowsByPeriod.get(pKey);
          if (!pm) continue;
          if (pm.CASH_INTEREST) {
            sumInt += Math.abs(pm.CASH_INTEREST.value);
            countInt++;
            refs.push(pm.CASH_INTEREST.ref);
          }
          if (pm.PIK_INTEREST) {
            sumInt += Math.abs(pm.PIK_INTEREST.value);
            countInt++;
            refs.push(pm.PIK_INTEREST.ref);
          }
          if (pm.UNUSED_FEE) {
            sumInt += Math.abs(pm.UNUSED_FEE.value);
            countInt++;
            refs.push(pm.UNUSED_FEE.ref);
          }
        }
        if (countInt > 0) {
          const actualTotInt = Math.abs(gp.TOTAL_INTEREST.value);
          const diff = actualTotInt - sumInt;
          const tol = tolFor(Math.max(sumInt, actualTotInt));
          if (Math.abs(diff) <= tol) {
            pushCheck({
              kind: "TOTAL_INTEREST_SUM",
              sheet: sc.sheetName,
              period: pKey,
              title: `Total Interest Expense Tie-Out (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: sumInt,
              actualValue: actualTotInt,
              formattedExpected: formatMoneyShort(sumInt, cur),
              formattedActual: formatMoneyShort(actualTotInt, cur),
              detail: `Sum of tranche cash interest, PIK interest & commitment fees on ${sc.sheetName} (${formatMoneyShort(sumInt, cur)}) ties to Reported Total Interest Expense.`,
              refs,
            });
          } else {
            pushCheck({
              kind: "TOTAL_INTEREST_SUM",
              sheet: sc.sheetName,
              period: pKey,
              title: `Total Interest Expense Tie-Out (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: sumInt,
              actualValue: actualTotInt,
              formattedExpected: formatMoneyShort(sumInt, cur),
              formattedActual: formatMoneyShort(actualTotInt, cur),
              detail: `Reported Total Interest Expense (${formatMoneyShort(actualTotInt, cur)}) disagrees with sum of tranche interest lines on ${sc.sheetName} (${formatMoneyShort(sumInt, cur)}) by ${formatMoneyShort(diff, cur)}.`,
              refs,
            });
          }
        }
      }

      // 3c. Excess Cash Flow Sweep Cap Guard
      if (gp?.CASH_AVAILABLE_FOR_SWEEP && !anyTrancheError && !sc.globalErroredByPeriodRole.has(`${pKey}::CASH_AVAILABLE_FOR_SWEEP`)) {
        const cap = Math.max(0, gp.CASH_AVAILABLE_FOR_SWEEP.value);
        let totalSweep = 0;
        const refs: DebtCellRef[] = [gp.CASH_AVAILABLE_FOR_SWEEP.ref];
        let hasSweep = false;
        for (const t of sc.tranches) {
          const sw = t.rowsByPeriod.get(pKey)?.OPTIONAL_SWEEP;
          if (sw) {
            totalSweep += Math.abs(sw.value);
            refs.push(sw.ref);
            hasSweep = true;
          }
        }
        if (hasSweep) {
          const tol = tolFor(Math.max(cap, totalSweep));
          if (totalSweep > cap + tol) {
            pushCheck({
              kind: "CASH_SWEEP_CAP",
              sheet: sc.sheetName,
              period: pKey,
              title: `Excess Cash Flow Sweep Cap (${pKey})`,
              status: "FAIL",
              severity: "RED",
              expectedValue: cap,
              actualValue: totalSweep,
              formattedExpected: `<= ${formatMoneyShort(cap, cur)}`,
              formattedActual: formatMoneyShort(totalSweep, cur),
              detail: `Total Optional Cash Sweep (${formatMoneyShort(totalSweep, cur)}) exceeds Cash Available for Optional Debt Repayment (${formatMoneyShort(cap, cur)}) by ${formatMoneyShort(totalSweep - cap, cur)}.`,
              refs,
            });
          } else {
            pushCheck({
              kind: "CASH_SWEEP_CAP",
              sheet: sc.sheetName,
              period: pKey,
              title: `Excess Cash Flow Sweep Cap (${pKey})`,
              status: "PASS",
              severity: "GREEN",
              expectedValue: cap,
              actualValue: totalSweep,
              formattedExpected: `<= ${formatMoneyShort(cap, cur)}`,
              formattedActual: formatMoneyShort(totalSweep, cur),
              detail: `Total Optional Cash Sweep (${formatMoneyShort(totalSweep, cur)}) is funded within Cash Available (${formatMoneyShort(cap, cur)}).`,
              refs,
            });
          }
        }
      }
    }
  }

  // Headline summary metrics strictly from primary debt sheet (RT23-05: never sum Base + Upside sheets!)
  const primarySheet = sheetContexts[0]!;
  const primaryPeriods = [...primarySheet.periodMeta.values()].sort((a, b) => a.orderNum - b.orderNum);
  const latestMeta = requestedPeriodKey
    ? primaryPeriods.find((p) => p.key === requestedPeriodKey) ?? primaryPeriods[primaryPeriods.length - 1]
    : primaryPeriods[primaryPeriods.length - 1];
  const latestKey = latestMeta?.key ?? periodEvaluated;
  const latestSummaries = summaries.filter((s) => s.sheet === primarySheet.sheetName && s.period === latestKey);
  const sumDefined = (vals: Array<number | undefined>): number | undefined => {
    const nums = vals.filter((v): v is number => typeof v === "number" && Number.isFinite(v));
    return nums.length > 0 ? nums.reduce((a, b) => a + b, 0) : undefined;
  };

  const totalBeginningDebt = sumDefined(latestSummaries.map((s) => s.beginningBalance));
  const totalEndingDebt = sumDefined(latestSummaries.map((s) => s.endingBalance));
  const totalCashInterest = sumDefined(latestSummaries.map((s) => (s.cashInterestExpense !== undefined ? Math.abs(s.cashInterestExpense) : undefined)));
  const totalPikInterest = sumDefined(latestSummaries.map((s) => (s.pikInterest !== undefined ? Math.abs(s.pikInterest) : undefined)));
  const totalUnusedFees = sumDefined(latestSummaries.map((s) => (s.unusedFee !== undefined ? Math.abs(s.unusedFee) : undefined)));
  const totalMandatoryAmort = sumDefined(latestSummaries.map((s) => (s.mandatoryAmort !== undefined ? Math.abs(s.mandatoryAmort) : undefined)));
  const totalOptionalSweep = sumDefined(latestSummaries.map((s) => (s.optionalSweep !== undefined ? Math.abs(s.optionalSweep) : undefined)));
  const totalInterestExpense =
    latestKey && primarySheet.globalByPeriod.get(latestKey)?.TOTAL_INTEREST
      ? Math.abs(primarySheet.globalByPeriod.get(latestKey)!.TOTAL_INTEREST!.value)
      : totalCashInterest !== undefined || totalPikInterest !== undefined
        ? (totalCashInterest ?? 0) + (totalPikInterest ?? 0) + (totalUnusedFees ?? 0)
        : undefined;
  const avgDebt =
    totalBeginningDebt !== undefined && totalEndingDebt !== undefined
      ? (totalBeginningDebt + totalEndingDebt) / 2
      : totalEndingDebt ?? totalBeginningDebt;
  // RT23-03: Annualize effectiveInterestRate on quarterly schedules (* 4)!
  const annualizeFactor = latestMeta?.granularity === "Q" ? 4 : 1;
  const effectiveInterestRate =
    totalInterestExpense !== undefined && avgDebt !== undefined && avgDebt > 0
      ? (totalInterestExpense / avgDebt) * annualizeFactor
      : undefined;
  // RT23-20: Aggregate utilization across ALL revolvers on primary sheet!
  const revolversWithCap = latestSummaries.filter((s) => s.isRevolver && s.commitmentLimit && s.commitmentLimit > 0 && s.endingBalance !== undefined);
  const revolverUtilizationPct =
    revolversWithCap.length > 0
      ? revolversWithCap.reduce((a, r) => a + r.endingBalance!, 0) / revolversWithCap.reduce((a, r) => a + r.commitmentLimit!, 0)
      : undefined;

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: DebtScheduleAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    periodEvaluated: latestKey,
    availablePeriods,
    currency: primaryCurrency,
    overallStatus,
    tranches: summaries,
    metrics: {
      totalBeginningDebt,
      totalEndingDebt,
      netDebtChange:
        totalBeginningDebt !== undefined && totalEndingDebt !== undefined ? totalEndingDebt - totalBeginningDebt : undefined,
      totalCashInterest,
      totalPikInterest,
      totalInterestExpense,
      totalMandatoryAmort,
      totalOptionalSweep,
      effectiveInterestRate,
      revolverUtilizationPct,
      trancheCount: sheetContexts.reduce((acc, sc) => acc + sc.tranches.length, 0),
    },
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function buildDebtScheduleMemoMarkdown(
  report: DebtScheduleAuditReport,
  meta?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push(`# Crossfoot Institutional LBO / Debt Schedule Audit Memo`);
  lines.push("");
  if (meta?.clientName) lines.push(`- **Client / Target:** ${mdEsc(meta.clientName)}`);
  lines.push(`- **Source Workbook:** \`${mdEsc(report.sourceName)}\``);
  lines.push(`- **Period Evaluated:** ${mdEsc(report.periodEvaluated ?? "All Periods")} (${report.availablePeriods.join(", ") || "N/A"})`);
  lines.push(`- **Overall Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warning · ${report.failCount} Fail)`);
  if (report.metrics.totalEndingDebt !== undefined) {
    lines.push(`- **Total Ending Debt (${mdEsc(report.periodEvaluated ?? "Latest")}):** ${formatMoneyShort(report.metrics.totalEndingDebt, report.currency)}`);
  }
  if (report.metrics.totalInterestExpense !== undefined) {
    lines.push(
      `- **Total Interest Expense:** ${formatMoneyShort(report.metrics.totalInterestExpense, report.currency)}${
        report.metrics.effectiveInterestRate !== undefined ? ` (Annualized Effective Rate: ${formatPct(report.metrics.effectiveInterestRate)})` : ""
      }`,
    );
  }
  lines.push("");
  lines.push("## Debt Tranche Roll-Forward Summary");
  lines.push("| Sheet | Tranche | Period | Beginning | Draws | PIK | Mandatory Amort | Optional Sweep | Ending |");
  lines.push("| --- | --- | --- | ---: | ---: | ---: | ---: | ---: | ---: |");
  for (const t of report.tranches) {
    const fmt = (v?: number) => (v === undefined ? "—" : formatMoneyShort(v, report.currency));
    lines.push(
      `| ${mdEsc(t.sheet)} | ${mdEsc(t.trancheName)} | ${mdEsc(t.period)} | ${fmt(t.beginningBalance)} | ${fmt(t.draws)} | ${fmt(t.pikInterest)} | ${fmt(t.mandatoryAmort)} | ${fmt(t.optionalSweep)} | ${fmt(t.endingBalance)} |`,
    );
  }
  lines.push("");
  lines.push("## Deterministic Debt Audit Checks");
  lines.push("| ID | Status | Check | Expected | Actual | Detail |");
  lines.push("| --- | --- | --- | ---: | ---: | --- |");
  for (const c of report.checks) {
    lines.push(
      `| ${c.id} | **${c.status}** | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | ${mdEsc(c.detail)} |`,
    );
  }
  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic LBO & debt schedule verification)._`);
  return lines.join("\n");
}
