/**
 * Crossfoot v5.4.0 — Institutional ASC 835-20 / IAS 23 Capitalized Interest & Construction-in-Progress (CIP)
 * Borrowing Costs, Weighted-Average Accumulated Expenditures (WAAE), Avoidable Interest Cap
 * & CIP-to-PP&E Commissioning Rollforward Audit Engine!
 *
 * Audits SIX deterministic ASC 835-20 / IAS 23 institutional proofs:
 *  1. `CAPINT_WAAE_AND_RATE_PROOF`:
 *     - Specific Borrowing WAAE + General Borrowing WAAE === Total WAAE
 *     - General Borrowing Weighted-Average Capitalization Rate === General Borrowing Interest / General Borrowing Principal
 *  2. `CAPINT_AVOIDABLE_AND_CAP_PROOF` (ASC 835-20-30-6 / IAS 23.12):
 *     - Specific Avoidable Interest === min(WAAE, Specific Principal) × Specific Rate − Temporary Investment Income (IAS 23.12)
 *     - General Avoidable Interest === max(0, WAAE − Specific Principal) × General Capitalization Rate
 *     - Total Avoidable Interest === Specific Avoidable Interest + General Avoidable Interest
 *     - Capitalization Ceiling Proof: Capitalized Interest === min(Total Avoidable Interest, Total Actual Interest Incurred)
 *       (explicitly catches illegal over-capitalization above Actual Interest & excess above Avoidable Interest!)
 *  3. `CAPINT_INTEREST_EXPENSE_BRIDGE`:
 *     - Total Actual Interest Incurred − Capitalized Interest === Net Interest Expense (P&L)
 *  4. `CAPINT_CIP_ROLLFORWARD_PROOF`:
 *     - Beginning CIP + CapEx Additions + Capitalized Interest − Transfers to In-Service PP&E − CIP Impairments === Ending CIP
 *     - Multi-period Opening Carryforward (Prior Ending CIP === Current Beginning CIP)
 *  5. `CAPINT_QUALITY_WATCH`:
 *     - High Capitalized Interest Intensity Watch (AMBER) when Capitalized Interest / Total Actual Interest Incurred > 35%
 *  6. `CAPINT_EVAL_ERROR`: Full Excel formula error detection on any CIP / capitalized interest cell.
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";
import { parsePureTemporalPeriod } from "./hedgeAudit.ts";

export type CapIntCheckKind =
  | "CAPINT_WAAE_AND_RATE_PROOF"
  | "CAPINT_AVOIDABLE_AND_CAP_PROOF"
  | "CAPINT_INTEREST_EXPENSE_BRIDGE"
  | "CAPINT_CIP_ROLLFORWARD_PROOF"
  | "CAPINT_QUALITY_WATCH"
  | "CAPINT_EVAL_ERROR";

export interface CapIntCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface CapIntAuditCheck {
  id: string;
  kind: CapIntCheckKind;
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
  refs: CapIntCellRef[];
}

export interface CapIntPeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  waaeTotal?: number;
  waaeSpecific?: number;
  waaeGeneral?: number;
  specificPrincipal?: number;
  specificRate?: number;
  tempInvestIncome?: number;
  generalPrincipal?: number;
  generalInterest?: number;
  generalCapRate?: number;
  avoidableSpecific?: number;
  avoidableGeneral?: number;
  avoidableTotal?: number;
  actualInterestTotal?: number;
  capitalizedInterest?: number;
  netInterestExpense?: number;
  begCip?: number;
  cipAdditions?: number;
  cipTransfersInService?: number;
  cipImpairment?: number;
  endCip?: number;
  refs: CapIntCellRef[];
}

export interface CapIntAuditMetrics {
  standardLabel: string;
  periodCount: number;
  hasAvoidableCap: boolean;
  hasInterestBridge: boolean;
  hasCipRollforward: boolean;
  latestWaae?: number;
  latestWaaeCurrency?: string;
  latestCapitalizedInterest?: number;
  latestCapIntCurrency?: string;
  latestEndCip?: number;
  latestEndCipCurrency?: string;
  latestCapIntIntensityPct?: number;
}

export interface CapIntAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: CapIntAuditMetrics;
  schedule: CapIntPeriodSnapshot[];
  checks: CapIntAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface CapIntAuditOptions {
  materiality?: number;
}

type CapIntKey =
  | "WAAE_TOTAL"
  | "WAAE_SPECIFIC"
  | "WAAE_GENERAL"
  | "SPEC_PRINCIPAL"
  | "SPEC_RATE"
  | "TEMP_INV_INCOME"
  | "GEN_PRINCIPAL"
  | "GEN_INTEREST"
  | "GEN_CAP_RATE"
  | "AVOID_SPECIFIC"
  | "AVOID_GENERAL"
  | "AVOID_TOTAL"
  | "ACTUAL_INT_TOTAL"
  | "CAP_INTEREST"
  | "NET_INT_EXPENSE"
  | "BEG_CIP"
  | "CIP_ADDITIONS"
  | "CIP_TRANSFERS"
  | "CIP_IMPAIRMENT"
  | "END_CIP";

const RATE_KEYS = new Set<CapIntKey>(["SPEC_RATE", "GEN_CAP_RATE"]);

const EXCEL_ERROR_RE =
  /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!|GETTING_DATA|BLOCKED!|CONNECT!|UNKNOWN!|FIELD!)$/i;

function detectCurrency(text: string): string | null {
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
  if (/\bUSD\b|US\$|\$/.test(text)) return "USD";
  return null;
}

function currencySymbol(ccy: string): string {
  switch (ccy) {
    case "EUR":
      return "€";
    case "GBP":
      return "£";
    case "JPY":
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
    default:
      return "$";
  }
}

function fmtCurrency(val: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtPct(val: number): string {
  return `${(val * 100).toFixed(2)}%`;
}

function detectUnitScaleFromText(text: string): number {
  const lower = text.toLowerCase();
  if (/(?:\bin\s+billions\b|\$b\b|\(\s*\$?\s*in\s+billions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*b(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000_000;
  }
  if (/(?:\bin\s+millions\b|\$m\b|\(\s*\$?\s*in\s+millions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*m(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000;
  }
  if (
    /(?:\bin\s+(?:thousands|000s?|'000|1000s?)\b|\$k\b|\(\s*\$?\s*(?:in\s+)?(?:thousands?|000s?|'000|1000s?)\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|hkd|sgd|nzd|mxn|brl|\$|€|£)?\s*(?:k|000s?|'000|1000s?|thousands?)\s*\))/i.test(
      lower,
    )
  ) {
    return 1_000;
  }
  return 1;
}

function isPercentFormatCode(numFmt?: string): boolean {
  if (!numFmt) return false;
  const cleaned = numFmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
  return cleaned.includes("%");
}

function getNumericFromCell(cell: XlsxCellModel): number | null {
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) return v;
  return null;
}

function getStringFromCell(cell: XlsxCellModel): string {
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  return "";
}

function getCellErrorString(cell: XlsxCellModel): string | null {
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

function colIndexToLetters(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

function isLikelyPeriodHeader(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 48) return false;
  if (parsePureTemporalPeriod(t) !== null) return true;
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4]\s*['’-]?\d{2,4}|[1-4]q\s*\d{2,4}|ytd|ltm|current\s+period|prior\s+period|project\s+[a-z0-9]+|phase\s+\d+)$/i.test(t)) {
    return true;
  }
  return false;
}

function detectLabelColumn(grid: Map<string, XlsxCellModel>, maxRow: number): number {
  let col1 = 0;
  let col2 = 0;
  const startR = maxRow >= 4 ? 3 : 1;
  for (let r = startR; r <= Math.min(maxRow, 50); r++) {
    if (grid.get(`${r}:1`) && getStringFromCell(grid.get(`${r}:1`)!)) col1 += 1;
    if (grid.get(`${r}:2`) && getStringFromCell(grid.get(`${r}:2`)!)) col2 += 1;
  }
  return col1 === 0 && col2 >= 2 ? 2 : 1;
}

function classifyCapIntLabel(label: string): CapIntKey | null {
  const l = label.toLowerCase().trim();
  if (!l) return null;

  // 1. Rates FIRST
  if (/\b(?:specific|construction)\s+(?:borrowing|debt|loan)\s+(?:interest\s+)?rate\b/i.test(l)) {
    return "SPEC_RATE";
  }
  // RT44-04: Support "Weighted average interest rate on general borrowings / debt" as well as "Capitalization rate"!
  if (
    /\b(?:general\s+(?:borrowing|debt)\s+)?(?:weighted[\s-]*average\s+)?capitalization\s+rate\b|\bweighted[\s-]*average\s+(?:general\s+)?(?:borrowing|interest)\s+rate(?:\s+on\s+general\s+(?:borrowings?|debt))?\b/i.test(
      l,
    )
  ) {
    return "GEN_CAP_RATE";
  }
  if (/%|\b(?:ratio|intensity|margin|pct|percent)\b/i.test(l)) return null;

  // 2. WAAE (Weighted-Average Accumulated Expenditures)
  if (/\b(?:specific\s+(?:borrowing\s+)?waae|waae\s+(?:funded\s+by|allocated\s+to)\s+specific)\b/i.test(l)) {
    return "WAAE_SPECIFIC";
  }
  if (/\b(?:general\s+(?:borrowing\s+)?waae|waae\s+(?:funded\s+by|allocated\s+to)\s+general|excess\s+waae)\b/i.test(l)) {
    return "WAAE_GENERAL";
  }
  if (/\b(?:total\s+)?(?:weighted[\s-]*average\s+accumulated\s+expenditures|waae)\b/i.test(l)) {
    return "WAAE_TOTAL";
  }

  // 3. Specific & General Borrowing Pools + IAS 23.12 Temporary Investment Income
  if (/\btemporary\s+investment\s+income\b|\binvestment\s+income\s+on\s+specific\s+borrowing/i.test(l)) {
    return "TEMP_INV_INCOME";
  }
  if (/\b(?:specific|construction)\s+(?:borrowing|debt|loan)\s+(?:principal|balance|amount)\b/i.test(l)) {
    return "SPEC_PRINCIPAL";
  }
  if (/\bgeneral\s+(?:borrowing|debt)\s+(?:principal|balance|pool|amount)\b/i.test(l)) {
    return "GEN_PRINCIPAL";
  }
  if (/\bgeneral\s+(?:borrowing|debt)\s+interest(?:\s+(?:incurred|cost|expense))?\b/i.test(l)) {
    return "GEN_INTEREST";
  }

  // 4. Construction-in-Progress (CIP) Rollforward BEFORE generic CAP_INTEREST (RT44-04: prevents "Capital Expenditures (including capitalized interest)" from colliding with CAP_INTEREST!)
  if (
    /\b(?:beginning|opening)\s+(?:construction(?:\s+work)?[\s-]*in[\s-]*progress|cip)\b|\b(?:construction(?:\s+work)?[\s-]*in[\s-]*progress|cip)\s*[,–—-]?\s*(?:beginning|opening)(?:\s+balance)?\b/i.test(
      l,
    )
  ) {
    return "BEG_CIP";
  }
  if (
    /\b(?:ending|closing)\s+(?:construction(?:\s+work)?[\s-]*in[\s-]*progress|cip)\b|\b(?:construction(?:\s+work)?[\s-]*in[\s-]*progress|cip)\s*[,–—-]?\s*(?:ending|closing)(?:\s+balance)?\b/i.test(
      l,
    )
  ) {
    return "END_CIP";
  }
  if (
    /\b(?:cip\s+additions?|construction(?:\s+work)?\s+in\s+progress\s+additions?|capital\s+expenditures?(?:\s*\(.*\))?|construction\s+(?:additions?|expenditures?|spend))\b/i.test(
      l,
    )
  ) {
    return "CIP_ADDITIONS";
  }
  if (
    /\b(?:transfers?\s+(?:out\s+|from\s+(?:construction(?:\s+work)?[\s-]*in[\s-]*progress|cip)\s+)?to\s+(?:in[\s-]*service\s+)?(?:pp&e|property,?\s+plant\s+(?:and|&)\s+equipment)|placed\s+in\s+service|commissioned\s+assets?|cip\s+transfers?\s+out)\b/i.test(
      l,
    )
  ) {
    return "CIP_TRANSFERS";
  }
  if (/\b(?:cip|construction(?:\s+work)?[\s-]*in[\s-]*progress)\s+(?:impairment|write[\s-]*off|write[\s-]*down)\b/i.test(l)) {
    return "CIP_IMPAIRMENT";
  }

  // 5. Avoidable Interest, Interest Bridge & Capitalized Interest Ceiling
  if (/\b(?:specific\s+(?:borrowing\s+)?avoidable\s+interest|avoidable\s+interest\s*[-–—:]?\s*specific)\b/i.test(l)) {
    return "AVOID_SPECIFIC";
  }
  if (/\b(?:general\s+(?:borrowing\s+)?avoidable\s+interest|avoidable\s+interest\s*[-–—:]?\s*general)\b/i.test(l)) {
    return "AVOID_GENERAL";
  }
  if (/\b(?:total\s+)?avoidable\s+interest\b|\bmaximum\s+capitalizable\s+interest\b/i.test(l)) {
    return "AVOID_TOTAL";
  }
  // RT44-04: Support "Total interest incurred" & "Total interest cost incurred" as well as "Total actual/gross interest incurred"!
  if (
    /\b(?:total\s+)?(?:actual|gross)\s+interest\s+(?:incurred|cost|expense)\b|\btotal\s+interest\s+(?:cost\s+)?incurred\b|\btotal\s+borrowing\s+costs?\s+incurred\b/i.test(
      l,
    )
  ) {
    return "ACTUAL_INT_TOTAL";
  }
  // RT44-04: Match "Interest expense, net of capitalized interest" as NET_INT_EXPENSE BEFORE CAP_INTEREST!
  if (
    (/\b(?:net\s+)?interest\s+expense\b|\binterest\s+expensed\b/i.test(l)) &&
    !/\b(?:cash\s+paid|amortization|deferred\s+tax|memo)\b/i.test(l)
  ) {
    return "NET_INT_EXPENSE";
  }
  // RT44-04: Reject non-capitalized-interest lines (amortization, accumulated, deferred tax, cash paid, memo) from stealing CAP_INTEREST!
  if (
    /\b(?:less:?\s*)?(?:capitalized\s+interest|interest\s+capitalized|borrowing\s+costs?\s+capitalized)\b/i.test(l) &&
    !/\b(?:amortization|accumulated|deferred\s+tax|cash\s+paid|impairment\s+of\s+capitalized|memo|net\s+of\s+accumulated)\b/i.test(l)
  ) {
    return "CAP_INTEREST";
  }

  return null;
}

export function runCapitalizedInterestAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: CapIntAuditOptions = {},
): CapIntAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): CapIntAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 835-20 / IAS 23",
      periodCount: 0,
      hasAvoidableCap: false,
      hasInterestBridge: false,
      hasCipRollforward: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  });

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) {
    return emptyReport(
      "USD",
      input.pdfModel
        ? ["ASC 835-20 / IAS 23 Capitalized Interest & CIP Borrowing Costs audit requires an Excel, CSV, or TSV workbook."]
        : [],
    );
  }

  let wbBanner = "";
  for (const sh of wb.sheets) {
    if (/^_Crossfoot_/i.test(sh.name)) continue;
    wbBanner += sh.name + " ";
    for (const c of sh.cells.values()) {
      if (c.row <= 3) {
        const s = getStringFromCell(c);
        if (s) wbBanner += s + " ";
      }
    }
  }
  const wbCurrency = detectCurrency(wbBanner) ?? "USD";
  const wbScale = detectUnitScaleFromText(wbBanner);

  const checks: CapIntAuditCheck[] = [];
  const schedule: CapIntPeriodSnapshot[] = [];
  const warnings: string[] = [];

  const pushCheck = (c: Omit<CapIntAuditCheck, "id">) => {
    checks.push({ id: `CI-${checks.length + 1}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 835-20 / IAS 23";
  let anySheetMatched = false;
  let hasAvoidableCap = false;
  let hasInterestBridge = false;
  let hasCipRollforward = false;

  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;

    let maxRow = 0;
    let maxCol = 0;
    const grid = new Map<string, XlsxCellModel>();
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      grid.set(`${cell.row}:${cell.col}`, cell);
    }

    const labelCol = detectLabelColumn(grid, maxRow);

    let headerRow = -1;
    let periods: Array<{ col: number; label: string }> = [];
    for (let r = 1; r <= Math.min(maxRow, 25); r++) {
      const rp: Array<{ col: number; label: string }> = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 30); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const n = getNumericFromCell(cell);
        const s = getStringFromCell(cell);
        if (n !== null && Number.isInteger(n) && n >= 1990 && n <= 2099 && !s) {
          rp.push({ col: c, label: `FY ${n}` });
        } else if (s && isLikelyPeriodHeader(s)) {
          rp.push({ col: c, label: s });
        }
      }
      if (rp.length > periods.length) {
        periods = rp;
        headerRow = r;
      }
    }
    if (periods.length === 0) {
      const colCounts = new Map<number, number>();
      for (let r = 1; r <= Math.min(maxRow, 200); r++) {
        const lc = grid.get(`${r}:${labelCol}`);
        if (!lc || !getStringFromCell(lc)) continue;
        for (let c = labelCol + 1; c <= Math.min(maxCol, 15); c++) {
          const cell = grid.get(`${r}:${c}`);
          if (cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null)) {
            colCounts.set(c, (colCounts.get(c) ?? 0) + 1);
          }
        }
      }
      let bestCol = -1;
      let bestCnt = 0;
      for (const [c, cnt] of colCounts.entries()) {
        if (cnt > bestCnt) {
          bestCnt = cnt;
          bestCol = c;
        }
      }
      if (bestCol >= labelCol + 1 && bestCnt >= 2) {
        const hc = grid.get(`1:${bestCol}`) ?? grid.get(`2:${bestCol}`);
        periods = [{ col: bestCol, label: (hc ? getStringFromCell(hc) : "") || "Current Period" }];
        headerRow = 1;
      }
    }
    if (periods.length === 0) continue;

    // Disambiguate duplicate period headers
    const labelCounts = new Map<string, number>();
    for (const p of periods) labelCounts.set(p.label, (labelCounts.get(p.label) ?? 0) + 1);
    const dupLabels = Array.from(labelCounts.entries()).filter(([, cnt]) => cnt > 1);
    if (dupLabels.length > 0) {
      warnings.push(
        `Sheet "${sheet.name}" has duplicate period column header(s) (${dupLabels.map(([l]) => l).join(", ")}); disambiguated by Excel column letter.`,
      );
      periods = periods.map((p) =>
        (labelCounts.get(p.label) ?? 0) > 1 ? { ...p, label: `${p.label} (Col ${colIndexToLetters(p.col)})` } : p,
      );
    }

    // Build bannerText strictly from title/header rows (no numeric data row pollution!)
    let bannerText = sheet.name + " ";
    for (let r = 1; r <= Math.min(maxRow, Math.max(headerRow, 8)); r++) {
      let rowHasNum = false;
      if (r > headerRow) {
        for (const p of periods) {
          const dc = grid.get(`${r}:${p.col}`);
          if (dc && (getNumericFromCell(dc) !== null || getCellErrorString(dc) !== null)) {
            rowHasNum = true;
            break;
          }
        }
      }
      if (rowHasNum) continue;
      for (let c = 1; c <= Math.min(maxCol, 15); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const st = getStringFromCell(cell);
        if (st) bannerText += st + " ";
      }
    }

    const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const mentionsIas23 = /\bias\s*23\b|\bifrs\b/i.test(bannerText);
    const mentionsAsc835 = /\basc\s*835(?:-20)?\b|\bu\.?s\.?\s+gaap\b/i.test(bannerText);
    const mentionsTaxExempt = /\btax[\s-]*exempt\b/i.test(bannerText);
    const sheetStd =
      mentionsIas23 && !mentionsAsc835
        ? "IAS 23"
        : mentionsAsc835 && !mentionsIas23
          ? "ASC 835-20"
          : "ASC 835-20 / IAS 23";
    const ceilRefLabel = sheetStd === "IAS 23" ? "IAS 23.12 / 23.14" : "ASC 835-20-30-6";
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);

    interface ExtractedCell {
      value: number;
      rawValue: number;
      isPercentFmt: boolean;
      label: string;
      ref: CapIntCellRef;
    }
    const seriesByCol = new Map<number, Map<CapIntKey, ExtractedCell>>();
    const errByCol = new Map<number, Map<CapIntKey, { err: string; label: string; ref: CapIntCellRef }>>();
    const matched = new Set<CapIntKey>();
    const dupRowWarned = new Set<string>();

    for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 300); r++) {
      const lc = grid.get(`${r}:${labelCol}`);
      const label = lc ? getStringFromCell(lc) : "";
      if (!label) continue;
      const key = classifyCapIntLabel(label);
      if (!key) continue;

      const rowSc = detectUnitScaleFromText(label);
      const effSc = RATE_KEYS.has(key) ? 1 : rowSc !== 1 ? rowSc : sheetScale;

      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell) continue;
        const isPctFmt = isPercentFormatCode(cell.numFmt);
        if (isPctFmt && !RATE_KEYS.has(key)) continue;
        const err = getCellErrorString(cell);
        if (err) {
          let ce = errByCol.get(p.col);
          if (!ce) {
            ce = new Map();
            errByCol.set(p.col, ce);
          }
          if (!ce.has(key)) {
            ce.set(key, { err, label, ref: { sheet: sheet.name, address: cell.address, label } });
          }
          matched.add(key);
          continue;
        }
        const rawN = getNumericFromCell(cell);
        if (rawN === null) continue;
        let val = rawN * effSc;
        if (RATE_KEYS.has(key) && !isPctFmt && rawN > 1 && rawN <= 100) {
          val = rawN / 100;
        }
        let cm = seriesByCol.get(p.col);
        if (!cm) {
          cm = new Map();
          seriesByCol.set(p.col, cm);
        }
        if (!cm.has(key)) {
          cm.set(key, { value: val, rawValue: rawN, isPercentFmt: isPctFmt, label, ref: { sheet: sheet.name, address: cell.address, label } });
          matched.add(key);
        } else {
          const dk = `${sheet.name}\0${p.col}\0${key}`;
          if (!dupRowWarned.has(dk)) {
            dupRowWarned.add(dk);
            warnings.push(
              `Sheet "${sheet.name}" (${p.label}) has duplicate "${key}" row at ${cell.address} ("${label}"); first row retained.`,
            );
          }
        }
      }
    }

    // Strict ASC 835-20 / IAS 23 anchor guard so generic PP&E or Debt sheets NEVER false-activate!
    const hasCapIntAnchor =
      matched.has("CAP_INTEREST") ||
      matched.has("WAAE_TOTAL") ||
      matched.has("AVOID_TOTAL") ||
      matched.has("AVOID_SPECIFIC") ||
      matched.has("AVOID_GENERAL") ||
      matched.has("GEN_CAP_RATE") ||
      (matched.has("BEG_CIP") && matched.has("END_CIP"));

    const hasVerifiablePair =
      (matched.has("WAAE_SPECIFIC") && matched.has("WAAE_GENERAL") && matched.has("WAAE_TOTAL")) ||
      (matched.has("GEN_PRINCIPAL") && matched.has("GEN_INTEREST") && matched.has("GEN_CAP_RATE")) ||
      (matched.has("WAAE_TOTAL") && matched.has("SPEC_PRINCIPAL") && matched.has("SPEC_RATE") && matched.has("AVOID_SPECIFIC")) ||
      (matched.has("WAAE_TOTAL") && matched.has("GEN_CAP_RATE") && matched.has("AVOID_GENERAL")) ||
      (matched.has("AVOID_SPECIFIC") && matched.has("AVOID_GENERAL") && matched.has("AVOID_TOTAL")) ||
      (matched.has("AVOID_TOTAL") && matched.has("ACTUAL_INT_TOTAL") && matched.has("CAP_INTEREST")) ||
      (matched.has("ACTUAL_INT_TOTAL") && matched.has("CAP_INTEREST") && matched.has("NET_INT_EXPENSE")) ||
      (matched.has("BEG_CIP") && matched.has("END_CIP") && (matched.has("CIP_ADDITIONS") || matched.has("CAP_INTEREST") || matched.has("CIP_TRANSFERS"))) ||
      (hasCapIntAnchor && errByCol.size > 0);

    if (!hasCapIntAnchor || !hasVerifiablePair) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = sheetCurrency;
    seenCurrencies.add(sheetCurrency);
    if (primaryStandard === "ASC 835-20 / IAS 23" && sheetStd !== "ASC 835-20 / IAS 23") {
      primaryStandard = sheetStd;
    }

    const orderedPeriods = [...periods].sort((a, b) => {
      const pa = parsePureTemporalPeriod(a.label);
      const pb = parsePureTemporalPeriod(b.label);
      if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
      return a.col - b.col;
    });

    let prevSnap: { period: string; endCip: number; ref: CapIntCellRef; seq?: number; gran?: string } | null = null;

    for (const pInfo of orderedPeriods) {
      const m = seriesByCol.get(pInfo.col) ?? new Map<CapIntKey, ExtractedCell>();
      const errs = errByCol.get(pInfo.col) ?? new Map<CapIntKey, { err: string; label: string; ref: CapIntCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      const period = pInfo.label;
      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "CAPINT_EVAL_ERROR",
          accountKey: "CAPINT_ERR",
          sheet: sheet.name,
          period,
          title: `Formula Error on ${eInfo.label} (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "Finite numeric value",
          formattedActual: eInfo.err,
          detail: `Cell ${sheet.name}!${eInfo.ref.address} ("${eInfo.label}") evaluated to Excel error ${eInfo.err}.`,
          refs: [eInfo.ref],
        });
      }
      const hasErr = (...keys: CapIntKey[]) => keys.some((k) => errs.has(k));

      const waaeTot = m.get("WAAE_TOTAL");
      const waaeSpec = m.get("WAAE_SPECIFIC");
      const waaeGen = m.get("WAAE_GENERAL");
      const specPrinc = m.get("SPEC_PRINCIPAL");
      const specRate = m.get("SPEC_RATE");
      const tempInv = m.get("TEMP_INV_INCOME");
      const genPrinc = m.get("GEN_PRINCIPAL");
      const genInt = m.get("GEN_INTEREST");
      const genRate = m.get("GEN_CAP_RATE");
      const avoidSpec = m.get("AVOID_SPECIFIC");
      const avoidGen = m.get("AVOID_GENERAL");
      const avoidTot = m.get("AVOID_TOTAL");
      const actualInt = m.get("ACTUAL_INT_TOTAL");
      const capInt = m.get("CAP_INTEREST");
      const netIntExp = m.get("NET_INT_EXPENSE");
      const begCip = m.get("BEG_CIP");
      const cipAdd = m.get("CIP_ADDITIONS");
      const cipTrf = m.get("CIP_TRANSFERS");
      const cipImp = m.get("CIP_IMPAIRMENT");
      const endCip = m.get("END_CIP");

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        waaeTotal: waaeTot?.value,
        waaeSpecific: waaeSpec?.value,
        waaeGeneral: waaeGen?.value,
        specificPrincipal: specPrinc?.value,
        specificRate: specRate?.value,
        tempInvestIncome: tempInv?.value,
        generalPrincipal: genPrinc?.value,
        generalInterest: genInt?.value,
        generalCapRate: genRate?.value,
        avoidableSpecific: avoidSpec?.value,
        avoidableGeneral: avoidGen?.value,
        avoidableTotal: avoidTot?.value,
        actualInterestTotal: actualInt?.value,
        capitalizedInterest: capInt?.value,
        netInterestExpense: netIntExp?.value,
        begCip: begCip?.value,
        cipAdditions: cipAdd?.value,
        cipTransfersInService: cipTrf?.value,
        cipImpairment: cipImp?.value,
        endCip: endCip?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // RT44-07: Explicit Domain-Bound Guards on Rates, WAAE, Principals & CIP Balances!
      const checkNonNeg = (cell: ExtractedCell | undefined, key: CapIntKey, name: string) => {
        if (!hasErr(key) && cell && cell.value < -moneyTol) {
          pushCheck({
            kind: "CAPINT_WAAE_AND_RATE_PROOF",
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(cell.value, sheetCurrency),
            detail: `${name} (${fmtCurrency(cell.value, sheetCurrency)}) cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };
      checkNonNeg(waaeTot, "WAAE_TOTAL", "Total WAAE");
      checkNonNeg(waaeSpec, "WAAE_SPECIFIC", "Specific WAAE");
      checkNonNeg(waaeGen, "WAAE_GENERAL", "General WAAE");
      checkNonNeg(specPrinc, "SPEC_PRINCIPAL", "Specific Borrowing Principal");
      checkNonNeg(genPrinc, "GEN_PRINCIPAL", "General Borrowing Principal");
      checkNonNeg(begCip, "BEG_CIP", "Beginning CIP");
      checkNonNeg(endCip, "END_CIP", "Ending CIP");

      const checkRateDomain = (cell: ExtractedCell | undefined, key: CapIntKey, name: string) => {
        if (!hasErr(key) && cell && (cell.value < 0 || cell.value > 0.5 || (!cell.isPercentFmt && (cell.rawValue < 0 || cell.rawValue > 100)))) {
          pushCheck({
            kind: "CAPINT_WAAE_AND_RATE_PROOF",
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid ${name} Outside 0%–50% Bounds (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "0.00% .. 50.00%",
            formattedActual: fmtPct(cell.value),
            detail: `${name} (${fmtPct(cell.value)}) is outside institutional borrowing rate bounds [0%, 50%].`,
            refs: [cell.ref],
          });
        }
      };
      checkRateDomain(specRate, "SPEC_RATE", "Specific Borrowing Rate");
      checkRateDomain(genRate, "GEN_CAP_RATE", "General Borrowing Capitalization Rate");

      // ── CHECK 1A: WAAE Split Proof (Specific WAAE + General WAAE === Total WAAE) ──
      if (!hasErr("WAAE_SPECIFIC", "WAAE_GENERAL", "WAAE_TOTAL") && waaeSpec && waaeGen && waaeTot && waaeSpec.value >= 0 && waaeGen.value >= 0 && waaeTot.value >= 0) {
        const expWaae = waaeSpec.value + waaeGen.value;
        const diff = Math.abs(waaeTot.value - expWaae);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CAPINT_WAAE_AND_RATE_PROOF",
          accountKey: "WAAE_SPLIT",
          sheet: sheet.name,
          period,
          title: ok ? `WAAE Specific + General Allocation Proof (${period})` : `WAAE Specific + General Allocation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expWaae,
          actualValue: waaeTot.value,
          formattedExpected: fmtCurrency(expWaae, sheetCurrency),
          formattedActual: fmtCurrency(waaeTot.value, sheetCurrency),
          detail: ok
            ? `Specific WAAE (${fmtCurrency(waaeSpec.value, sheetCurrency)}) + General WAAE (${fmtCurrency(waaeGen.value, sheetCurrency)}) ties to Total WAAE (${fmtCurrency(waaeTot.value, sheetCurrency)}).`
            : `Expected Total WAAE ${fmtCurrency(expWaae, sheetCurrency)}, but schedule reports ${fmtCurrency(waaeTot.value, sheetCurrency)}.`,
          refs: [waaeSpec.ref, waaeGen.ref, waaeTot.ref],
        });
      }

      // ── CHECK 1B: General Borrowing Weighted-Average Capitalization Rate Proof ──
      if (!hasErr("GEN_PRINCIPAL", "GEN_INTEREST", "GEN_CAP_RATE") && genPrinc && genInt && genRate && genPrinc.value > 0 && genRate.value >= 0 && genRate.value <= 0.5) {
        const expRate = Math.abs(genInt.value) / genPrinc.value;
        const diff = Math.abs(genRate.value - expRate);
        const ok = diff <= 0.0015;
        pushCheck({
          kind: "CAPINT_WAAE_AND_RATE_PROOF",
          accountKey: "GEN_CAP_RATE",
          sheet: sheet.name,
          period,
          title: ok ? `General Borrowing Capitalization Rate Proof (${period})` : `General Borrowing Capitalization Rate Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expRate,
          actualValue: genRate.value,
          formattedExpected: fmtPct(expRate),
          formattedActual: fmtPct(genRate.value),
          detail: ok
            ? `General Borrowing Interest (${fmtCurrency(Math.abs(genInt.value), sheetCurrency)}) / General Principal (${fmtCurrency(genPrinc.value, sheetCurrency)}) ties to Capitalization Rate (${fmtPct(genRate.value)}).`
            : `Expected General Borrowing Capitalization Rate ${fmtPct(expRate)}, but schedule reports ${fmtPct(genRate.value)}.`,
          refs: [genInt.ref, genPrinc.ref, genRate.ref],
        });
      }

      // ── CHECK 2A (RT44-01, RT44-02, RT44-08): Specific Borrowing Avoidable Interest Proof ──
      // Strict branch-scoped hasErr + GAAP (ASC 835-20-30-3 & 30-10) vs IFRS (IAS 23.12 full specific principal & temp inv income offset floored at 0)!
      const isIas23Specific = sheetStd === "IAS 23";
      const deductTempInv = isIas23Specific || mentionsTaxExempt;
      const avoidSpecErrKeys: CapIntKey[] = [
        "SPEC_RATE",
        "AVOID_SPECIFIC",
        ...(waaeSpec
          ? (["WAAE_SPECIFIC"] as CapIntKey[])
          : isIas23Specific
            ? (["SPEC_PRINCIPAL"] as CapIntKey[])
            : (["WAAE_TOTAL", "SPEC_PRINCIPAL"] as CapIntKey[])),
        ...(deductTempInv ? (["TEMP_INV_INCOME"] as CapIntKey[]) : []),
      ];
      const hasSpecBase = waaeSpec !== undefined || (isIas23Specific ? specPrinc !== undefined : waaeTot !== undefined && specPrinc !== undefined);
      if (!hasErr(...avoidSpecErrKeys) && specRate && specRate.value >= 0 && specRate.value <= 0.5 && avoidSpec && hasSpecBase) {
        hasAvoidableCap = true;
        // RT44-02: Under IAS 23.12, specific borrowing cost uses full specific principal even when WAAE < Specific Principal!
        const specBase = waaeSpec
          ? waaeSpec.value
          : isIas23Specific
            ? specPrinc!.value
            : Math.min(waaeTot!.value, specPrinc!.value);
        if (specBase >= 0) {
          const grossSpecAvoid = specBase * specRate.value;
          // RT44-01: Under IAS 23.12 (or tax-exempt ASC 835-20-30-11), deduct temp inv income & floor at 0;
          // under US GAAP ASC 835-20-30-10, do NOT deduct temp inv income!
          const netSpecAvoid = Math.max(0, grossSpecAvoid - Math.abs(tempInv?.value ?? 0));
          const expSpecAvoid = deductTempInv ? netSpecAvoid : grossSpecAvoid;
          // Under unspecified mixed banner with tempInv present, accept either US GAAP or IAS 23 treatment!
          const diff =
            sheetStd === "ASC 835-20 / IAS 23" && tempInv
              ? Math.min(Math.abs(avoidSpec.value - grossSpecAvoid), Math.abs(avoidSpec.value - netSpecAvoid))
              : Math.abs(avoidSpec.value - expSpecAvoid);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CAPINT_AVOIDABLE_AND_CAP_PROOF",
            accountKey: "AVOID_SPECIFIC",
            sheet: sheet.name,
            period,
            title: ok ? `Specific Borrowing Avoidable Interest Proof (${period})` : `Specific Borrowing Avoidable Interest Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expSpecAvoid,
            actualValue: avoidSpec.value,
            formattedExpected: fmtCurrency(expSpecAvoid, sheetCurrency),
            formattedActual: fmtCurrency(avoidSpec.value, sheetCurrency),
            detail: ok
              ? `Specific Borrowing Base (${fmtCurrency(specBase, sheetCurrency)}) × ${fmtPct(specRate.value)}${deductTempInv && tempInv ? ` − Temp Investment Income (${fmtCurrency(Math.abs(tempInv.value), sheetCurrency)}, floored at 0)` : ""} ties to Specific Avoidable Interest (${fmtCurrency(avoidSpec.value, sheetCurrency)}).`
              : `Expected Specific Avoidable Interest ${fmtCurrency(expSpecAvoid, sheetCurrency)} (${isIas23Specific ? "IAS 23.12" : "ASC 835-20-30-3/10"}), but schedule reports ${fmtCurrency(avoidSpec.value, sheetCurrency)}.`,
            refs: [waaeSpec?.ref, isIas23Specific ? undefined : waaeTot?.ref, specPrinc?.ref, specRate.ref, deductTempInv ? tempInv?.ref : undefined, avoidSpec.ref].filter(
              (x): x is CapIntCellRef => Boolean(x),
            ),
          });
        }
      }

      // ── CHECK 2B (RT44-08): General Borrowing Avoidable Interest Proof (branch-scoped hasErr!) ──
      const avoidGenErrKeys: CapIntKey[] = [
        "GEN_CAP_RATE",
        "AVOID_GENERAL",
        ...(waaeGen ? (["WAAE_GENERAL"] as CapIntKey[]) : (["WAAE_TOTAL", "SPEC_PRINCIPAL"] as CapIntKey[])),
      ];
      if (!hasErr(...avoidGenErrKeys) && genRate && genRate.value >= 0 && genRate.value <= 0.5 && avoidGen && (waaeGen || waaeTot)) {
        hasAvoidableCap = true;
        const genBase = waaeGen ? waaeGen.value : Math.max(0, waaeTot!.value - (specPrinc?.value ?? 0));
        if (genBase >= 0) {
          const expGenAvoid = genBase * genRate.value;
          const diff = Math.abs(avoidGen.value - expGenAvoid);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CAPINT_AVOIDABLE_AND_CAP_PROOF",
            accountKey: "AVOID_GENERAL",
            sheet: sheet.name,
            period,
            title: ok ? `General Borrowing Avoidable Interest Proof (${period})` : `General Borrowing Avoidable Interest Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expGenAvoid,
            actualValue: avoidGen.value,
            formattedExpected: fmtCurrency(expGenAvoid, sheetCurrency),
            formattedActual: fmtCurrency(avoidGen.value, sheetCurrency),
            detail: ok
              ? `General Borrowing WAAE (${fmtCurrency(genBase, sheetCurrency)}) × Capitalization Rate (${fmtPct(genRate.value)}) ties to General Avoidable Interest (${fmtCurrency(avoidGen.value, sheetCurrency)}).`
              : `Expected General Avoidable Interest ${fmtCurrency(expGenAvoid, sheetCurrency)}, but schedule reports ${fmtCurrency(avoidGen.value, sheetCurrency)}.`,
            refs: [waaeGen?.ref, waaeGen ? undefined : waaeTot?.ref, waaeGen ? undefined : specPrinc?.ref, genRate.ref, avoidGen.ref].filter(
              (x): x is CapIntCellRef => Boolean(x),
            ),
          });
        }
      }

      // ── CHECK 2C: Total Avoidable Interest === Specific + General Avoidable Interest ──
      if (!hasErr("AVOID_SPECIFIC", "AVOID_GENERAL", "AVOID_TOTAL") && avoidSpec && avoidGen && avoidTot) {
        hasAvoidableCap = true;
        const expTotAvoid = avoidSpec.value + avoidGen.value;
        const diff = Math.abs(avoidTot.value - expTotAvoid);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CAPINT_AVOIDABLE_AND_CAP_PROOF",
          accountKey: "AVOID_TOTAL",
          sheet: sheet.name,
          period,
          title: ok ? `Total Avoidable Interest Sum Proof (${period})` : `Total Avoidable Interest Sum Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTotAvoid,
          actualValue: avoidTot.value,
          formattedExpected: fmtCurrency(expTotAvoid, sheetCurrency),
          formattedActual: fmtCurrency(avoidTot.value, sheetCurrency),
          detail: ok
            ? `Specific Avoidable (${fmtCurrency(avoidSpec.value, sheetCurrency)}) + General Avoidable (${fmtCurrency(avoidGen.value, sheetCurrency)}) ties to Total Avoidable Interest (${fmtCurrency(avoidTot.value, sheetCurrency)}).`
            : `Expected Total Avoidable Interest ${fmtCurrency(expTotAvoid, sheetCurrency)}, but schedule reports ${fmtCurrency(avoidTot.value, sheetCurrency)}.`,
          refs: [avoidSpec.ref, avoidGen.ref, avoidTot.ref],
        });
      }

      // RT44-06: Actual Interest Incurred Floor Proof (`Total Actual Interest >= Specific Interest + General Interest`)!
      const isActualNegConv = actualInt !== undefined && actualInt.value < 0;
      const actualIntMag = actualInt ? Math.abs(actualInt.value) : undefined;
      if (
        !hasErr("ACTUAL_INT_TOTAL", "SPEC_PRINCIPAL", "SPEC_RATE", "GEN_INTEREST") &&
        actualInt &&
        actualIntMag !== undefined &&
        ((specPrinc && specRate && specPrinc.value >= 0 && specRate.value >= 0) || genInt)
      ) {
        const minSpecInt = specPrinc && specRate && specPrinc.value >= 0 && specRate.value >= 0 ? specPrinc.value * specRate.value : 0;
        const minGenInt = genInt ? Math.abs(genInt.value) : 0;
        const minTotalInt = minSpecInt + minGenInt;
        if (actualIntMag + moneyTol < minTotalInt) {
          hasAvoidableCap = true;
          pushCheck({
            kind: "CAPINT_AVOIDABLE_AND_CAP_PROOF",
            accountKey: "ACTUAL_INT_FLOOR",
            sheet: sheet.name,
            period,
            title: `Total Actual Interest Below Component Borrowing Interest (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: minTotalInt,
            actualValue: actualIntMag,
            formattedExpected: `>= ${fmtCurrency(minTotalInt, sheetCurrency)}`,
            formattedActual: fmtCurrency(actualIntMag, sheetCurrency),
            detail: `Reported Total Actual Interest Incurred (${fmtCurrency(actualIntMag, sheetCurrency)}) is below Specific + General Borrowing Interest (${fmtCurrency(minTotalInt, sheetCurrency)}).`,
            refs: [actualInt.ref, specPrinc?.ref, specRate?.ref, genInt?.ref].filter((x): x is CapIntCellRef => Boolean(x)),
          });
        }
      }

      // RT44-03: Preserve signed CAP_INTEREST — ONLY treat negative CAP_INTEREST as a contra deduction when explicitly labeled "Less:" / contra!
      const isExplicitContraCapInt = capInt !== undefined && /^(?:less\b|\(\s*less\b|deduct\b|contra\b)/i.test(capInt.label.trim());
      const capIntSigned = capInt ? (isExplicitContraCapInt && capInt.value < 0 ? -capInt.value : capInt.value) : undefined;
      if (!hasErr("CAP_INTEREST") && capInt && capIntSigned !== undefined && capIntSigned < -moneyTol) {
        hasAvoidableCap = true;
        pushCheck({
          kind: "CAPINT_AVOIDABLE_AND_CAP_PROOF",
          accountKey: "CAPINT_SIGN_ERROR",
          sheet: sheet.name,
          period,
          title: `Invalid Negative Capitalized Interest (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: ">= $0.00",
          formattedActual: fmtCurrency(capInt.value, sheetCurrency),
          detail: `Capitalized Interest (${fmtCurrency(capInt.value, sheetCurrency)}) is negative without a "Less:" contra-expense label — verify sign convention.`,
          refs: [capInt.ref],
        });
      }

      // ── CHECK 2D (RT44-03, RT44-05): Capitalization Ceiling (`CapInt === min(Avoidable, Actual)`) ──
      if (!hasErr("AVOID_TOTAL", "ACTUAL_INT_TOTAL", "CAP_INTEREST") && avoidTot && actualInt && capInt && capIntSigned !== undefined && capIntSigned >= -moneyTol && actualIntMag !== undefined) {
        hasAvoidableCap = true;
        const expCap = Math.max(0, Math.min(avoidTot.value, actualIntMag));
        const diff = Math.abs(capIntSigned - expCap);
        const ok = diff <= moneyTol;
        const overActual = capIntSigned > actualIntMag + moneyTol;
        const overAvoid = capIntSigned > avoidTot.value + moneyTol;
        pushCheck({
          kind: "CAPINT_AVOIDABLE_AND_CAP_PROOF",
          accountKey: "CAPINT_CEILING",
          sheet: sheet.name,
          period,
          title: ok
            ? `${ceilRefLabel} Capitalized Interest Ceiling Proof (${period})`
            : overActual
              ? `${ceilRefLabel} Illegal Over-Capitalization Above Actual Interest (${period})`
              : overAvoid
                ? `${ceilRefLabel} Capitalized Interest Exceeds Avoidable Interest (${period})`
                : `${ceilRefLabel} Capitalized Interest Ceiling Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCap,
          actualValue: capIntSigned,
          formattedExpected: fmtCurrency(expCap, sheetCurrency),
          formattedActual: fmtCurrency(capIntSigned, sheetCurrency),
          detail: ok
            ? `Capitalized Interest (${fmtCurrency(capIntSigned, sheetCurrency)}) equals min(Avoidable Interest ${fmtCurrency(avoidTot.value, sheetCurrency)}, Actual Interest Incurred ${fmtCurrency(actualIntMag, sheetCurrency)}).`
            : `Expected Capitalized Interest ${fmtCurrency(expCap, sheetCurrency)} (lower of Avoidable ${fmtCurrency(avoidTot.value, sheetCurrency)} and Actual ${fmtCurrency(actualIntMag, sheetCurrency)}), but schedule reports ${fmtCurrency(capIntSigned, sheetCurrency)}.`,
          refs: [avoidTot.ref, actualInt.ref, capInt.ref],
        });
      }

      // ── CHECK 3 (RT44-03): Signed P&L Net Interest Expense Bridge (NO Math.abs masking sign-flipped expense!) ──
      if (!hasErr("ACTUAL_INT_TOTAL", "CAP_INTEREST", "NET_INT_EXPENSE") && actualInt && capInt && netIntExp && capIntSigned !== undefined && actualIntMag !== undefined) {
        hasInterestBridge = true;
        const expNetIntSigned = isActualNegConv ? actualInt.value + capIntSigned : actualInt.value - capIntSigned;
        const diff = Math.abs(netIntExp.value - expNetIntSigned);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CAPINT_INTEREST_EXPENSE_BRIDGE",
          accountKey: "INT_EXP_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok ? `P&L Net Interest Expense Bridge Proof (${period})` : `P&L Net Interest Expense Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNetIntSigned,
          actualValue: netIntExp.value,
          formattedExpected: fmtCurrency(expNetIntSigned, sheetCurrency),
          formattedActual: fmtCurrency(netIntExp.value, sheetCurrency),
          detail: ok
            ? `Total Actual Interest (${fmtCurrency(actualInt.value, sheetCurrency)}) net of Capitalized Interest (${fmtCurrency(capIntSigned, sheetCurrency)}) ties to Net Interest Expense (${fmtCurrency(netIntExp.value, sheetCurrency)}).`
            : `Expected Net Interest Expense ${fmtCurrency(expNetIntSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(netIntExp.value, sheetCurrency)}.`,
          refs: [actualInt.ref, capInt.ref, netIntExp.ref],
        });
      }

      // ── CHECK 4 (RT44-04, RT44-09): Construction-in-Progress (CIP) Rollforward & Multi-Period Carryforward ──
      const capAddIncludesCapInt =
        cipAdd !== undefined && /\bincluding\s+capitalized\s+interest\b/i.test(cipAdd.label);
      if (cipAdd && cipAdd.value < -moneyTol && !/\b(?:reclass|reversal|adjustment|net)\b/i.test(cipAdd.label)) {
        warnings.push(
          `Sheet "${sheet.name}" (${period}) has negative CIP Additions (${fmtCurrency(cipAdd.value, sheetCurrency)}) without a reclassification/reversal label.`,
        );
      }
      if (!hasErr("BEG_CIP", "CIP_ADDITIONS", "CAP_INTEREST", "CIP_TRANSFERS", "CIP_IMPAIRMENT", "END_CIP") && begCip && endCip && begCip.value >= 0 && endCip.value >= 0 && (cipAdd || capInt || cipTrf || cipImp)) {
        hasCipRollforward = true;
        const capIntToAdd = capAddIncludesCapInt ? 0 : (capIntSigned ?? 0);
        const expEndCip =
          begCip.value +
          (cipAdd?.value ?? 0) +
          capIntToAdd -
          Math.abs(cipTrf?.value ?? 0) -
          Math.abs(cipImp?.value ?? 0);
        const diff = Math.abs(endCip.value - expEndCip);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CAPINT_CIP_ROLLFORWARD_PROOF",
          accountKey: "CIP_ROLLFORWARD",
          sheet: sheet.name,
          period,
          title: ok ? `Construction-in-Progress (CIP) Rollforward Proof (${period})` : `Construction-in-Progress (CIP) Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndCip,
          actualValue: endCip.value,
          formattedExpected: fmtCurrency(expEndCip, sheetCurrency),
          formattedActual: fmtCurrency(endCip.value, sheetCurrency),
          detail: ok
            ? `Beg CIP (${fmtCurrency(begCip.value, sheetCurrency)}) + Additions${capAddIncludesCapInt ? " (incl. CapInt)" : capInt ? " + CapInt" : ""} − Transfers/Impairment ties to End CIP (${fmtCurrency(endCip.value, sheetCurrency)}).`
            : `Expected Ending CIP ${fmtCurrency(expEndCip, sheetCurrency)}, but schedule reports ${fmtCurrency(endCip.value, sheetCurrency)}.`,
          refs: [begCip.ref, cipAdd?.ref, capAddIncludesCapInt ? undefined : capInt?.ref, cipTrf?.ref, cipImp?.ref, endCip.ref].filter(
            (x): x is CapIntCellRef => Boolean(x),
          ),
        });
      }

      const curParsed = parsePureTemporalPeriod(period);
      if (prevSnap && begCip && !hasErr("BEG_CIP")) {
        const isConsec =
          prevSnap.seq !== undefined &&
          curParsed !== null &&
          prevSnap.gran === curParsed.granularity &&
          curParsed.seq === prevSnap.seq + 1;
        if (isConsec) {
          hasCipRollforward = true;
          const diff = Math.abs(begCip.value - prevSnap.endCip);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CAPINT_CIP_ROLLFORWARD_PROOF",
            accountKey: "CIP_CARRYFORWARD",
            sheet: sheet.name,
            period,
            title: ok
              ? `CIP Opening Carryforward Proof (${prevSnap.period} -> ${period})`
              : `CIP Opening Carryforward Break (${prevSnap.period} -> ${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prevSnap.endCip,
            actualValue: begCip.value,
            formattedExpected: fmtCurrency(prevSnap.endCip, sheetCurrency),
            formattedActual: fmtCurrency(begCip.value, sheetCurrency),
            detail: ok
              ? `Beginning CIP (${fmtCurrency(begCip.value, sheetCurrency)}) ties to prior Ending CIP (${prevSnap.period}).`
              : `Beginning CIP (${fmtCurrency(begCip.value, sheetCurrency)}) does not match prior Ending CIP (${fmtCurrency(prevSnap.endCip, sheetCurrency)}).`,
            refs: [prevSnap.ref, begCip.ref],
          });
        }
      }
      if (endCip && !hasErr("END_CIP")) {
        prevSnap = {
          period,
          endCip: endCip.value,
          ref: endCip.ref,
          seq: curParsed?.seq,
          gran: curParsed?.granularity,
        };
      } else {
        prevSnap = null;
      }

      // ── CHECK 5: High Capitalized Interest Intensity Watch (>35% of Actual Interest Incurred) ──
      if (!hasErr("ACTUAL_INT_TOTAL", "CAP_INTEREST") && actualInt && capInt && actualIntMag !== undefined && capIntSigned !== undefined && capIntSigned > 0 && actualIntMag > moneyTol) {
        const intensity = capIntSigned / actualIntMag;
        if (intensity > 0.35) {
          pushCheck({
            kind: "CAPINT_QUALITY_WATCH",
            accountKey: "CAPINT_INTENSITY",
            sheet: sheet.name,
            period,
            title: `High Capitalized Interest Intensity Watch (${fmtPct(intensity)}) (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.35,
            actualValue: intensity,
            formattedExpected: "<= 35.00%",
            formattedActual: fmtPct(intensity),
            detail: `Capitalized Interest (${fmtCurrency(capIntSigned, sheetCurrency)}) represents ${fmtPct(intensity)} of Total Actual Interest (${fmtCurrency(actualIntMag, sheetCurrency)}) — adjust Interest Coverage covenants to include capitalized interest in cash interest denominator.`,
            refs: [capInt.ref, actualInt.ref],
          });
        }
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across ASC 835-20 / IAS 23 capitalized interest schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CapIntAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedSched = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    return a.periodIndex - b.periodIndex;
  });
  const rev = [...sortedSched].reverse();
  const latestW = rev.find((s) => s.waaeTotal !== undefined);
  const latestC = rev.find((s) => s.capitalizedInterest !== undefined);
  const latestE = rev.find((s) => s.endCip !== undefined);
  const latestIntPair = rev.find(
    (s) => s.capitalizedInterest !== undefined && s.actualInterestTotal !== undefined && Math.abs(s.actualInterestTotal) > 0,
  );

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      periodCount: schedule.length,
      hasAvoidableCap,
      hasInterestBridge,
      hasCipRollforward,
      latestWaae: latestW?.waaeTotal,
      latestWaaeCurrency: latestW?.currency ?? primaryCurrency ?? wbCurrency,
      latestCapitalizedInterest: latestC?.capitalizedInterest !== undefined ? Math.abs(latestC.capitalizedInterest) : undefined,
      latestCapIntCurrency: latestC?.currency ?? primaryCurrency ?? wbCurrency,
      latestEndCip: latestE?.endCip,
      latestEndCipCurrency: latestE?.currency ?? primaryCurrency ?? wbCurrency,
      latestCapIntIntensityPct: latestIntPair
        ? Math.abs(latestIntPair.capitalizedInterest!) / Math.abs(latestIntPair.actualInterestTotal!)
        : undefined,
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
  return s
    .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "")
    .replace(/[\r\n\t]+/g, " ")
    .replace(/\|/g, "\\|")
    .trim();
}

export function buildCapitalizedInterestAuditMemoMarkdown(
  report: CapIntAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot ASC 835-20 / IAS 23 Capitalized Interest & CIP Borrowing Costs Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${mdCell(report.metrics.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (report.metrics.latestWaae !== undefined) {
    lines.push(`- **Weighted-Average Accumulated Expenditures (WAAE):** ${fmtCurrency(report.metrics.latestWaae, report.metrics.latestWaaeCurrency ?? ccy)}`);
  }
  if (report.metrics.latestCapitalizedInterest !== undefined) {
    lines.push(`- **Capitalized Interest:** ${fmtCurrency(report.metrics.latestCapitalizedInterest, report.metrics.latestCapIntCurrency ?? ccy)}`);
  }
  if (report.metrics.latestEndCip !== undefined) {
    lines.push(`- **Ending Construction-in-Progress (CIP):** ${fmtCurrency(report.metrics.latestEndCip, report.metrics.latestEndCipCurrency ?? ccy)}`);
  }
  if (report.metrics.latestCapIntIntensityPct !== undefined) {
    lines.push(`- **Capitalized Interest Intensity:** ${fmtPct(report.metrics.latestCapIntIntensityPct)}`);
  }
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push("", "## Audit Checks", "| ID | Period | Check | Expected | Actual | Status |", "| --- | --- | --- | --- | --- | --- |");
  for (const c of report.checks) {
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period ?? "—")} | ${mdCell(c.title)} | ${mdCell(c.formattedExpected ?? "—")} | ${mdCell(c.formattedActual ?? "—")} | **${c.status}** |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  lines.push(
    "",
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 835-20 / IAS 23 capitalized interest & CIP verifier)._`,
  );
  return lines.join("\n");
}
