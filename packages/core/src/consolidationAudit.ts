/**
 * Crossfoot v4.7.0 — Institutional ASC 810 / IFRS 10 Intercompany Consolidation,
 * Non-Controlling Interest (NCI) Rollforward & ASC 323 / IAS 28 Equity-Method Investments Audit Engine!
 *
 * Audits:
 *  1. Consolidating Worksheet Horizontal Roll-Up Proof (Parent + Subsidiaries + Eliminations === Consolidated)
 *     + Consolidated Balance Sheet Accounting Identity (Total Assets === Total Liabilities + Total Equity)
 *  2. Intercompany Eliminations Completeness Proof:
 *     - Consolidated IC Receivables === 0 & Consolidated IC Payables === 0 + IC Receivable/Payable Symmetry
 *     - Consolidated IC Revenue === 0 & Consolidated IC COGS/Expense === 0 + IC Revenue/Expense Symmetry
 *     - Consolidated Investment in Subsidiaries === 0
 *     - ASC 810-10-45-1 Unrealized Intercompany Profit in Ending Inventory (Ending IC Inventory * IC Gross Margin %)
 *  3. ASC 810-10-45-20 / IFRS 10 Non-Controlling Interest (NCI) Rollforward & Net Income Attribution:
 *     - Net Income Attributable to Parent + Net Income Attributable to NCI === Consolidated Net Income
 *     - Subsidiary Net Income * NCI Ownership % === Net Income Attributable to NCI
 *     - Beg NCI + NCI Net Income + NCI OCI - NCI Dividends + Acquisitions/Contributions + Disposals + FX === End NCI
 *     - Chronological Multi-Period Carryforward (End NCI(t) === Beg NCI(t+1))
 *  4. ASC 323 / IAS 28 Equity-Method Investments Rollforward & Share of Earnings:
 *     - Affiliate Net Income * Equity-Method Ownership % (- Basis Amortization) === Equity in Earnings of Affiliates
 *     - Beg Equity-Method + Contributions + Equity Earnings + Affiliate OCI - Dividends Received - Basis Amort - Impairment + FX === End Equity-Method
 *     - ASC 323-10-35-20 Carrying Value Floor (End Equity-Method >= 0) & Significant Influence Ownership Band [20%, 50%] Watch
 *     - Chronological Multi-Period Carryforward (End Equity-Method(t) === Beg Equity-Method(t+1))
 *  5. Formula Evaluation Error Audit (`CONSOL_EVAL_ERROR`) on any consolidation/NCI/equity-method cell.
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

export type ConsolidationCheckKind =
  | "CONSOL_ROLLUP_PROOF"
  | "CONSOL_ELIM_PROOF"
  | "CONSOL_NCI_ROLLFORWARD_PROOF"
  | "CONSOL_EQUITY_METHOD_PROOF"
  | "CONSOL_EVAL_ERROR";

export interface ConsolidationCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface ConsolidationAuditCheck {
  id: string;
  kind: ConsolidationCheckKind;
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
  refs: ConsolidationCellRef[];
}

export interface ConsolidationRollupLine {
  sheet: string;
  currency: string;
  lineItem: string;
  parentValue?: number;
  subsidiariesTotal: number;
  eliminationsValue?: number;
  expectedConsolidated: number;
  reportedConsolidated: number;
  variance: number;
  status: "PASS" | "FAIL";
  refs: ConsolidationCellRef[];
}

export interface ConsolidationPeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // Intercompany Eliminations & Unrealized Profit
  icReceivables?: number;
  icPayables?: number;
  icRevenue?: number;
  icExpense?: number;
  icEndingInventory?: number;
  icGrossMarginPct?: number;
  unrealizedIcProfit?: number;
  // Net Income Attribution & NCI Rollforward (ASC 810)
  consolidatedNetIncome?: number;
  parentNetIncome?: number;
  subsidiaryNetIncome?: number;
  nciOwnershipPct?: number;
  begNci?: number;
  nciNetIncome?: number;
  nciOci?: number;
  nciDividends?: number;
  nciAcquisitions?: number;
  nciDisposals?: number;
  nciFxOther?: number;
  endNci?: number;
  // Equity-Method Investments (ASC 323 / IAS 28)
  begEquityMethod?: number;
  emContributions?: number;
  affiliateNetIncome?: number;
  emOwnershipPct?: number;
  emShareOfEarnings?: number;
  emShareOfOci?: number;
  emDividendsReceived?: number;
  emBasisAmortization?: number;
  emImpairmentDisposals?: number;
  emFxOther?: number;
  endEquityMethod?: number;
  refs: ConsolidationCellRef[];
}

export interface ConsolidationAuditMetrics {
  standardLabel: string;
  hasConsolidatingWorksheet: boolean;
  entityColumnCount: number;
  rollupLineCount: number;
  periodCount: number;
  latestConsolidatedNetIncome?: number;
  latestEndNci?: number;
  latestEndEquityMethod?: number;
  latestUnrealizedIcProfit?: number;
}

export interface ConsolidationAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: ConsolidationAuditMetrics;
  rollupLines: ConsolidationRollupLine[];
  schedule: ConsolidationPeriodSnapshot[];
  checks: ConsolidationAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface ConsolidationAuditOptions {
  materiality?: number;
}

type ConsolSeriesKey =
  | "IC_RECEIVABLES"
  | "IC_PAYABLES"
  | "IC_REVENUE"
  | "IC_EXPENSE"
  | "IC_ENDING_INVENTORY"
  | "IC_GROSS_MARGIN_PCT"
  | "UNREALIZED_IC_PROFIT"
  | "CONSOL_NET_INCOME"
  | "PARENT_NET_INCOME"
  | "SUBSIDIARY_NET_INCOME"
  | "NCI_OWNERSHIP_PCT"
  | "BEG_NCI"
  | "NCI_NET_INCOME"
  | "NCI_OCI"
  | "NCI_DIVIDENDS"
  | "NCI_ACQUISITIONS"
  | "NCI_DISPOSALS"
  | "NCI_FX_OTHER"
  | "END_NCI"
  | "BEG_EM"
  | "EM_CONTRIBUTIONS"
  | "AFFILIATE_NET_INCOME"
  | "EM_OWNERSHIP_PCT"
  | "EM_SHARE_EARNINGS"
  | "EM_SHARE_OCI"
  | "EM_DIVIDENDS_RECEIVED"
  | "EM_BASIS_AMORT"
  | "EM_IMPAIRMENT_DISPOSALS"
  | "EM_FX_OTHER"
  | "END_EM";

const PCT_KEYS = new Set<ConsolSeriesKey>(["IC_GROSS_MARGIN_PCT", "NCI_OWNERSHIP_PCT", "EM_OWNERSHIP_PCT"]);
const BALANCE_CONFLICT_KEYS = new Set<ConsolSeriesKey>([
  "BEG_NCI",
  "END_NCI",
  "BEG_EM",
  "END_EM",
  "CONSOL_NET_INCOME",
  "PARENT_NET_INCOME",
]);

interface ExtractedConsolCell {
  value: number;
  rawNumber: number;
  scale: number;
  isPercentFmt: boolean;
  isBpsLabel: boolean;
  hasExplicitPctLabel: boolean;
  label: string;
  ref: ConsolidationCellRef;
}

type ConsolSectionHint = "DEFAULT" | "ELIM" | "NCI" | "EQUITY_METHOD";

function detectCurrency(text: string): string | null {
  if (/\b(?:EUR|€)\b|€/.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/.test(text)) return "GBP";
  if (/\b(?:JPY|¥)\b/.test(text)) return "JPY";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\b(?:USD|\$)\b|\$/.test(text)) return "USD";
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

function fmtPct(ratio: number): string {
  return `${(ratio * 100).toFixed(2)}%`;
}

function detectUnitScaleFromText(text: string): number {
  const lower = text.toLowerCase();
  if (/(?:\bin\s+billions\b|\$b\b|\(\s*\$?\s*in\s+billions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*b(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000_000;
  }
  if (/(?:\bin\s+millions\b|\$m\b|\(\s*\$?\s*in\s+millions?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*m(?:n|illions?)?\s*\))/i.test(lower)) {
    return 1_000_000;
  }
  if (/(?:\bin\s+thousands\b|\$k\b|\(\s*\$?\s*in\s+thousands?\s*\)|\(\s*(?:usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:k|000s?|thousands?)\s*\))/i.test(lower)) {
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
  const errRe = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!)$/i;
  if (typeof cell.evaluatedValue === "string" && errRe.test(cell.evaluatedValue.trim())) {
    return cell.evaluatedValue.trim().toUpperCase();
  }
  if (typeof cell.cachedValue === "string" && errRe.test(cell.cachedValue.trim())) {
    return cell.cachedValue.trim().toUpperCase();
  }
  if (cell.staleCheckStatus === "EVAL_ERROR") return "#ERROR!";
  return null;
}

function outflowImpact(cell: ExtractedConsolCell | undefined): number {
  if (!cell) return 0;
  return cell.value > 0 ? -cell.value : cell.value;
}

function isLikelyPeriodHeader(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 48) return false;
  if (parsePureTemporalPeriod(t) !== null) return true;
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4]\s*['’-]?\d{2,4}|[1-4]q\s*\d{2,4}|ytd|ltm|current\s+period|prior\s+period)$/i.test(t)) {
    return true;
  }
  return false;
}

function normalizeRateValue(cell: ExtractedConsolCell, rowMaxAbsUnformatted: number, rowHasExplicitPctLabel: boolean): number {
  if (cell.isPercentFmt) return cell.rawNumber;
  if (cell.isBpsLabel) return cell.rawNumber / 10_000;
  if (rowHasExplicitPctLabel || rowMaxAbsUnformatted >= 1.0) return cell.rawNumber / 100;
  return cell.rawNumber;
}

const NON_ACCOUNTING_AFFILIATE_RE = /\b(?:marketing|program|referral|commission|partner\s+program|store\s+associate|sales\s+associate|payroll|hr\b|employee)\b/i;

function detectSectionHint(label: string): ConsolSectionHint | null {
  const l = label.toLowerCase();
  if (
    !NON_ACCOUNTING_AFFILIATE_RE.test(l) &&
    /\b(?:equity[\s-]*method|joint\s+ventures?|asc\s*323|ias\s*28|investments?\s+in\s+(?:affiliates?|associates?)|(?:affiliates?|associates?)\s+(?:rollforward|schedule|investments?|earnings))\b/i.test(l)
  ) {
    return "EQUITY_METHOD";
  }
  if (/\b(?:non[\s-]*controlling\s+interest|minority\s+interest|\bnci\b)\b/i.test(l)) {
    return "NCI";
  }
  if (/\b(?:intercompany|eliminations?|unrealized\s+(?:intercompany|ic)\s+profit|consolidation\s+adjustments?)\b/i.test(l)) {
    return "ELIM";
  }
  return null;
}

function isConsolidationSpecificRowLabel(label: string): boolean {
  if (NON_ACCOUNTING_AFFILIATE_RE.test(label)) return false;
  return /\b(?:non[\s-]*controlling\s+interest|minority\s+interest|\bnci\b|intercompany|\bic\s+(?:receivables?|payables?|revenue|sales|cogs|expense|inventory|gross\s+margin|profit)|unrealized\s+(?:intercompany|ic)|equity[\s-]*method|equity\s+in\s+(?:earnings|income)\s+of|(?:affiliate|associate|investee|jv|joint\s+venture)\s+(?:net\s+(?:income|earnings|loss)|dividends?|oci|investment)|dividends?\s+received\s+from\s+(?:affiliates?|associates?)|share\s+of\s+(?:earnings|net\s+income|profit)\s+of\s+(?:affiliates?|associates?)|attributable\s+to\s+(?:parent|nci|non[\s-]*controlling)|investment\s+in\s+(?:consolidated\s+)?(?:subsidiar|sub\s+[a-z0-9]+))/i.test(
    label,
  );
}

function classifyConsolLabel(
  label: string,
  sectionHint: ConsolSectionHint,
  sheetContext: ConsolSectionHint,
): ConsolSeriesKey | null {
  const l = label.toLowerCase().trim();
  if (!l || NON_ACCOUNTING_AFFILIATE_RE.test(l)) return null;

  const effSec = sectionHint !== "DEFAULT" ? sectionHint : sheetContext;

  // Intercompany & Unrealized Profit rows (explicit keywords take precedence)
  if (/\b(?:unrealized\s+(?:intercompany|ic)\s+profit|elimination\s+of\s+(?:intercompany|ic)\s+profit|deferred\s+(?:intercompany|ic)\s+profit)\b/i.test(l)) {
    return "UNREALIZED_IC_PROFIT";
  }
  if (/\b(?:intercompany|ic)\s+(?:gross\s+)?margin\b/i.test(l) || (effSec === "ELIM" && /\bgross\s+margin\b/i.test(l))) {
    return "IC_GROSS_MARGIN_PCT";
  }
  if (/\b(?:ending\s+)?(?:intercompany|ic)\s+inventory\b/i.test(l) || /\binventory\s+from\s+(?:intercompany|ic|affiliate)\b/i.test(l)) {
    return "IC_ENDING_INVENTORY";
  }
  if (/\b(?:intercompany|ic)\s+(?:accounts?\s+)?receivables?\b/i.test(l) || /\bdue\s+from\s+(?:affiliates?|subsidiaries|parent)\b/i.test(l)) {
    return "IC_RECEIVABLES";
  }
  if (/\b(?:intercompany|ic)\s+(?:accounts?\s+)?payables?\b/i.test(l) || /\bdue\s+to\s+(?:affiliates?|subsidiaries|parent)\b/i.test(l)) {
    return "IC_PAYABLES";
  }
  if (/\b(?:intercompany|ic)\s+(?:revenue|sales)\b/i.test(l)) {
    return "IC_REVENUE";
  }
  if (/\b(?:intercompany|ic)\s+(?:cogs|cost\s+of\s+(?:goods\s+sold|sales|revenue)|expenses?)\b/i.test(l)) {
    return "IC_EXPENSE";
  }

  // Consolidated vs Parent vs Subsidiary Net Income Attribution
  if (/\bconsolidated\s+net\s+(?:income|earnings|loss)\b/i.test(l) || /\btotal\s+consolidated\s+net\s+(?:income|earnings)\b/i.test(l)) {
    return "CONSOL_NET_INCOME";
  }
  if (/\bnet\s+(?:income|earnings|loss)\s+attributable\s+to\s+(?:parent|controlling\s+interest|shareholders|stockholders|common)\b/i.test(l)) {
    return "PARENT_NET_INCOME";
  }
  if (/\bnet\s+(?:income|earnings|loss)\s+attributable\s+to\s+(?:nci|non[\s-]*controlling|minority)\b/i.test(l) || /\bnci\s+(?:share\s+of\s+)?net\s+(?:income|earnings)\b/i.test(l)) {
    return "NCI_NET_INCOME";
  }
  if (/\b(?:partially[\s-]*owned\s+)?subsidiary\s+net\s+(?:income|earnings|loss)\b/i.test(l)) {
    return "SUBSIDIARY_NET_INCOME";
  }

  // NCI Rollforward & Ownership % (RT37-02 & RT37-06: check balances & activity BEFORE Ownership %, route buyouts vs sales to NCI!)
  const isNciLabel = /\b(?:non[\s-]*controlling|minority|\bnci\b)\b/i.test(l);
  if (isNciLabel || effSec === "NCI") {
    if (/\b(?:beginning|opening)\b/i.test(l) && (isNciLabel || /\b(?:balance|equity|interest)\b/i.test(l))) {
      return "BEG_NCI";
    }
    if (/\b(?:ending|closing)\b/i.test(l) && (isNciLabel || /\b(?:balance|equity|interest)\b/i.test(l))) {
      return "END_NCI";
    }
    if (/\b(?:oci|other\s+comprehensive\s+income)\b/i.test(l)) return "NCI_OCI";
    if (/\b(?:dividends?|distributions?)\b/i.test(l)) return "NCI_DIVIDENDS";
    // RT37-06: Parent buying out NCI (`Acquisition/Purchase of NCI`) is an OUTFLOW (`NCI_DISPOSALS`), whereas `Sale of Subsidiary Interest to NCI` is an INFLOW (`NCI_ACQUISITIONS`)!
    if (/\b(?:sale|issuance)\s+of\s+.*?\bto\s+(?:nci|non[\s-]*controlling|minority)\b/i.test(l)) {
      return "NCI_ACQUISITIONS";
    }
    if (
      /\b(?:acquisition|purchase|buyout|redemption)\s+of\s+(?:nci|non[\s-]*controlling|minority)\b/i.test(l) ||
      /\b(?:disposals?|redemptions?|buyouts?|step[\s-]*up)\b/i.test(l)
    ) {
      return "NCI_DISPOSALS";
    }
    if (/\b(?:acquisitions?|contributions?|additions?|issuances?)\b/i.test(l)) return "NCI_ACQUISITIONS";
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation|other)\b/i.test(l)) return "NCI_FX_OTHER";
    if (/\b(?:net\s+(?:income|earnings|loss)|share\s+of\s+income)\b/i.test(l)) return "NCI_NET_INCOME";
    // RT37-02: Require explicit ownership/percentage cue — NEVER match bare "interest"!
    if (
      /\b(?:ownership|equity\s+stake)\b/i.test(l) ||
      /\b(?:nci|non[\s-]*controlling\s+interest|minority\s+interest)\s*(?:%|pct|percent|percentage)\b/i.test(l) ||
      /\b(?:%|pct|percent|percentage)\b/i.test(l)
    ) {
      return "NCI_OWNERSHIP_PCT";
    }
  }

  // Equity-Method Investments (ASC 323 / IAS 28) (RT37-02 & RT37-10: activity rows before Ownership %, match "New Equity-Method Investments")
  const isEmLabel = /\b(?:equity[\s-]*method|affiliate|associate|joint\s+venture|investee)\b/i.test(l);
  if (isEmLabel || effSec === "EQUITY_METHOD") {
    if (/\b(?:affiliate|associate|investee|jv|joint\s+venture)\s+net\s+(?:income|earnings|loss)\b/i.test(l)) {
      return "AFFILIATE_NET_INCOME";
    }
    if (/\b(?:beginning|opening)\b/i.test(l) && (isEmLabel || /\b(?:balance|investment|carrying)\b/i.test(l))) {
      return "BEG_EM";
    }
    if (/\b(?:ending|closing)\b/i.test(l) && (isEmLabel || /\b(?:balance|investment|carrying)\b/i.test(l))) {
      return "END_EM";
    }
    if (/\b(?:basis\s+difference|fair\s+value\s+step[\s-]*up|amortization)\b/i.test(l)) return "EM_BASIS_AMORT";
    if (/\b(?:dividends?\s+received|cash\s+dividends?|distributions?\s+received|dividends?)\b/i.test(l)) return "EM_DIVIDENDS_RECEIVED";
    if (/\b(?:impairment|disposals?|sales?\s+of\s+investment|write[\s-]*down)\b/i.test(l)) return "EM_IMPAIRMENT_DISPOSALS";
    if (
      /\b(?:contributions?|new\s+(?:[\w-]+\s+){0,2}investments?|acquisitions?|additions?|capital\s+calls?|purchases?\s+of\s+(?:equity[\s-]*method|affiliate|associate))\b/i.test(
        l,
      )
    ) {
      return "EM_CONTRIBUTIONS";
    }
    if (/\b(?:oci|other\s+comprehensive\s+income)\b/i.test(l)) return "EM_SHARE_OCI";
    if (/\b(?:equity\s+in\s+(?:earnings|income)|share\s+of\s+(?:earnings|net\s+income|profit)|income\s+from\s+(?:affiliates?|associates?|equity[\s-]*method))\b/i.test(l)) {
      return "EM_SHARE_EARNINGS";
    }
    if (/\b(?:fx|foreign\s+(?:currency|exchange)|translation|other)\b/i.test(l)) return "EM_FX_OTHER";
    if (
      /\b(?:ownership|equity\s+stake)\b/i.test(l) ||
      /\bvoting\s+(?:interest|stake|%|pct|percent|percentage|power)\b/i.test(l) ||
      /\b(?:%|pct|percent|percentage)\b/i.test(l)
    ) {
      return "EM_OWNERSHIP_PCT";
    }
  }

  return null;
}

interface ConsolidatingLayout {
  headerRow: number;
  labelCol: number;
  parentCol: number | null;
  subCols: Array<{ col: number; label: string }>;
  elimCols: Array<{ col: number; label: string }>;
  elimDrCols: Array<{ col: number; label: string }>;
  elimCrCols: Array<{ col: number; label: string }>;
  consolCol: number;
  consolLabel: string;
}

function detectLabelColumn(grid: Map<string, XlsxCellModel>, maxRow: number): number {
  let col1Strings = 0;
  let col2Strings = 0;
  for (let r = 1; r <= Math.min(maxRow, 40); r++) {
    const c1 = grid.get(`${r}:1`);
    const c2 = grid.get(`${r}:2`);
    if (c1 && getStringFromCell(c1)) col1Strings += 1;
    if (c2 && getStringFromCell(c2)) col2Strings += 1;
  }
  return col1Strings === 0 && col2Strings >= 2 ? 2 : 1;
}

function detectConsolidatingWorksheetLayout(
  grid: Map<string, XlsxCellModel>,
  maxRow: number,
  maxCol: number,
  labelCol: number,
): ConsolidatingLayout | null {
  for (let r = 1; r <= Math.min(maxRow, 12); r++) {
    let parentCol: number | null = null;
    const candidateEntityCols: Array<{ col: number; label: string }> = [];
    const elimCols: Array<{ col: number; label: string }> = [];
    const elimDrCols: Array<{ col: number; label: string }> = [];
    const elimCrCols: Array<{ col: number; label: string }> = [];
    let consolCol = -1;
    let consolLabel = "";
    let firstBoundaryCol = Infinity;

    for (let c = labelCol + 1; c <= Math.min(maxCol, 40); c++) {
      const cell = grid.get(`${r}:${c}`);
      if (!cell) continue;
      const s = getStringFromCell(cell);
      if (!s) continue;
      const low = s.toLowerCase();

      // RT37-03: Exclude Pre-Elimination Subtotal / Combined columns from BOTH entities AND eliminations!
      if (/\b(?:pre[\s-]*elim|combined\s+(?:subtotal|total)?|subtotal|unadjusted\s+total)\b/i.test(low)) {
        if (c < firstBoundaryCol) firstBoundaryCol = c;
        continue;
      }

      const isElimHdr =
        /\b(?:eliminations?|elim\.?|consol(?:idation)?\s+adj(?:ustments?)?|intercompany\s+elim)\b/i.test(low) ||
        (/^(?:adj\.?|adjustments?)$/i.test(low.trim()) && !/\badjusted\b/i.test(low));
      if (isElimHdr) {
        if (c < firstBoundaryCol) firstBoundaryCol = c;
        // RT37-04: Detect paired Debit / Credit elimination columns!
        if (/\b(?:dr\.?|debit)\b/i.test(low) && !/\b(?:cr\.?|credit)\b/i.test(low)) {
          elimDrCols.push({ col: c, label: s });
        } else if (/\b(?:cr\.?|credit)\b/i.test(low) && !/\b(?:dr\.?|debit)\b/i.test(low)) {
          elimCrCols.push({ col: c, label: s });
        } else {
          elimCols.push({ col: c, label: s });
        }
      } else if (
        /\b(?:consolidated|total\s+consolidated|group\s+total|consolidated\s+total)\b/i.test(low) &&
        !/\b(?:prior|comparative|py\b|ly\b|pre[\s-]*elim)\b/i.test(low)
      ) {
        if (c < firstBoundaryCol) firstBoundaryCol = c;
        // RT37-03: Keep FIRST Consolidated column — never overwrite with Prior Consolidated!
        if (consolCol === -1) {
          consolCol = c;
          consolLabel = s;
        }
      } else if (/\b(?:parent|holding\s+co|holdco|topco|headquarters)\b/i.test(low) && parentCol === null) {
        parentCol = c;
      } else if (
        !isLikelyPeriodHeader(s) &&
        !/\b(?:notes?|ref|reference|variance|diff|check|total|prior|comparative)\b/i.test(low)
      ) {
        candidateEntityCols.push({ col: c, label: s });
      }
    }

    const totalElimColCount = elimCols.length + elimDrCols.length + elimCrCols.length;
    // RT37-03: Accept ALL entity columns before the first subtotal/elim/consolidated column (e.g. "Alpha", "Acme Europe", "BrandCo", "SubCo")!
    const subCols = candidateEntityCols.filter((ec) => ec.col < firstBoundaryCol);

    if (consolCol > 0 && totalElimColCount >= 1 && (parentCol !== null || subCols.length >= 1)) {
      return {
        headerRow: r,
        labelCol,
        parentCol,
        subCols,
        elimCols,
        elimDrCols,
        elimCrCols,
        consolCol,
        consolLabel,
      };
    }
  }
  return null;
}

function isEliminationMustZeroRow(label: string): "IC_REC" | "IC_PAY" | "IC_REV" | "IC_EXP" | "INV_SUB" | null {
  const l = label.toLowerCase();
  if (/\b(?:intercompany|ic)\s+(?:accounts?\s+)?receivables?\b/i.test(l) || /\bdue\s+from\s+(?:affiliates?|subsidiaries|parent)\b/i.test(l)) {
    return "IC_REC";
  }
  if (/\b(?:intercompany|ic)\s+(?:accounts?\s+)?payables?\b/i.test(l) || /\bdue\s+to\s+(?:affiliates?|subsidiaries|parent)\b/i.test(l)) {
    return "IC_PAY";
  }
  if (/\b(?:intercompany|ic)\s+(?:revenue|sales)\b/i.test(l)) {
    return "IC_REV";
  }
  if (/\b(?:intercompany|ic)\s+(?:cogs|cost\s+of\s+(?:goods\s+sold|sales|revenue)|expenses?)\b/i.test(l)) {
    return "IC_EXP";
  }
  // RT37-08: Match "Investment in Sub US" / "Investment in Consolidated Subsidiaries" (exclude equity-method/affiliate/associate)
  if (
    !/\b(?:equity[\s-]*method|affiliate|associate|joint\s+venture)\b/i.test(l) &&
    /\binvestment\s+in\s+(?:consolidated\s+)?(?:subsidiar(?:y|ies)|sub\s+[a-z0-9]+)\b/i.test(l)
  ) {
    return "INV_SUB";
  }
  return null;
}

function isCreditNormalAccount(label: string): boolean {
  const l = label.toLowerCase();
  return /\b(?:revenue|sales|income|profit|liabilities?|payables?|debt|equity|capital|retained\s+earnings|reserves?|nci|non[\s-]*controlling)\b/i.test(
    l,
  ) && !/\b(?:cost\s+of\s+sales|cost\s+of\s+revenue|receivables?|prepaid|investment)\b/i.test(l);
}

export function runConsolidationAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: ConsolidationAuditOptions = {},
): ConsolidationAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): ConsolidationAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 810 / ASC 323 / IFRS 10",
      hasConsolidatingWorksheet: false,
      entityColumnCount: 0,
      rollupLineCount: 0,
      periodCount: 0,
    },
    rollupLines: [],
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  });

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) return emptyReport();

  let wbCurrency = "USD";
  let wbCurrencyFound = false;
  let wbScale = 1;
  for (const s of wb.sheets) {
    if (/^_Crossfoot_/i.test(s.name)) continue;
    let txt = s.name + " ";
    for (const c of s.cells.values()) {
      if (c.row <= 4) {
        const st = getStringFromCell(c);
        if (st) txt += st + " ";
      }
    }
    if (!wbCurrencyFound) {
      const ccy = detectCurrency(txt);
      if (ccy) {
        wbCurrency = ccy;
        wbCurrencyFound = true;
      }
    }
    if (wbScale === 1) {
      const sc = detectUnitScaleFromText(txt);
      if (sc !== 1) wbScale = sc;
    }
    if (wbCurrencyFound && wbScale !== 1) break;
  }

  const checks: ConsolidationAuditCheck[] = [];
  const warnings: string[] = [];
  const rollupLines: ConsolidationRollupLine[] = [];
  const schedule: ConsolidationPeriodSnapshot[] = [];
  let checkSeq = 0;
  const pushCheck = (c: Omit<ConsolidationAuditCheck, "id">) => {
    checkSeq += 1;
    checks.push({ id: `CON-${checkSeq}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 810 / ASC 323 / IFRS 10";
  let anySheetMatched = false;
  let hasConsolidatingWorksheet = false;
  let maxEntityColCount = 0;

  for (const sheet of wb.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;

    let maxRow = 0;
    let maxCol = 0;
    const grid = new Map<string, XlsxCellModel>();
    let bannerText = sheet.name + " ";
    for (const cell of sheet.cells.values()) {
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      grid.set(`${cell.row}:${cell.col}`, cell);
      if (cell.row <= 4) {
        const st = getStringFromCell(cell);
        if (st) bannerText += st + " ";
      }
    }

    const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const mentionsIfrs = /\b(?:ifrs\s*10|ias\s*28)\b/i.test(bannerText);
    const mentionsAsc = /\b(?:asc\s*810|asc\s*323)\b/i.test(bannerText);
    const sheetStd =
      mentionsIfrs && !mentionsAsc ? "IFRS 10 / IAS 28" : mentionsAsc && !mentionsIfrs ? "ASC 810 / ASC 323" : "ASC 810 / ASC 323 / IFRS 10";

    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);

    // ── PATH A: Consolidating Worksheet Horizontal Roll-Up & Intercompany Eliminations ──
    const labelCol = detectLabelColumn(grid, maxRow);
    const layout = detectConsolidatingWorksheetLayout(grid, maxRow, maxCol, labelCol);
    const pathAConsumedRows = new Set<number>();
    if (layout) {
      hasConsolidatingWorksheet = true;
      anySheetMatched = true;
      if (primaryCurrency === null) primaryCurrency = sheetCurrency;
      seenCurrencies.add(sheetCurrency);
      if (primaryStandard === "ASC 810 / ASC 323 / IFRS 10" && sheetStd !== "ASC 810 / ASC 323 / IFRS 10") {
        primaryStandard = sheetStd;
      }
      const entityCols = [
        ...(layout.parentCol !== null ? [{ col: layout.parentCol, label: "Parent", isParent: true }] : []),
        ...layout.subCols.map((sc) => ({ col: sc.col, label: sc.label, isParent: false })),
      ];
      if (entityCols.length > maxEntityColCount) maxEntityColCount = entityCols.length;
      const hasDrCrElims = layout.elimDrCols.length > 0 && layout.elimCrCols.length > 0;
      const allElimCols = [...layout.elimCols, ...layout.elimDrCols, ...layout.elimCrCols];

      let consolTotalAssets: { val: number; ref: ConsolidationCellRef } | null = null;
      let consolTotalLiab: { val: number; ref: ConsolidationCellRef } | null = null;
      let consolTotalEquity: { val: number; ref: ConsolidationCellRef } | null = null;
      let consolTotalLiabEq: { val: number; ref: ConsolidationCellRef } | null = null;
      // RT37-08: Accumulate ALL IC rows rather than overwriting!
      let icRecPreElim: { val: number; refs: ConsolidationCellRef[] } | null = null;
      let icPayPreElim: { val: number; refs: ConsolidationCellRef[] } | null = null;
      let icRevPreElim: { val: number; refs: ConsolidationCellRef[] } | null = null;
      let icExpPreElim: { val: number; refs: ConsolidationCellRef[] } | null = null;

      for (let r = layout.headerRow + 1; r <= Math.min(maxRow, 300); r++) {
        const c1 = grid.get(`${r}:${layout.labelCol}`);
        const label = c1 ? getStringFromCell(c1) : "";
        if (!label) continue;
        // Skip ratio / percentage / per-share rows from additive horizontal roll-up!
        if (/\b(?:margin|ratio|%|percent|pct|eps|per\s+share|ownership|tax\s+rate|multiple)\b/i.test(label)) continue;

        const rowSc = detectUnitScaleFromText(label);
        const effSc = rowSc !== 1 ? rowSc : sheetScale;
        const rowTol = hasExplicitMateriality ? Math.max(materiality, 1e-6 * effSc) : Math.max(1, effSc * 0.01);

        const allCols = [...entityCols.map((e) => e.col), ...allElimCols.map((e) => e.col), layout.consolCol];
        let rowHasEvalErr = false;
        for (const col of allCols) {
          const cell = grid.get(`${r}:${col}`);
          if (!cell) continue;
          const err = getCellErrorString(cell);
          if (err) {
            rowHasEvalErr = true;
            pushCheck({
              kind: "CONSOL_EVAL_ERROR",
              sheet: sheet.name,
              title: `Formula Error on Consolidating Line "${label}"`,
              status: "FAIL",
              severity: "RED",
              formattedExpected: "Finite numeric value",
              formattedActual: err,
              detail: `Cell ${sheet.name}!${cell.address} ("${label}") evaluated to Excel error ${err}.`,
              refs: [{ sheet: sheet.name, address: cell.address, label }],
            });
          }
        }
        if (rowHasEvalErr) {
          pathAConsumedRows.add(r);
          continue;
        }

        const consolCell = grid.get(`${r}:${layout.consolCol}`);
        if (!consolCell) continue;
        if (isPercentFormatCode(consolCell.numFmt)) continue;
        const consolRaw = getNumericFromCell(consolCell);
        if (consolRaw === null) continue;
        const consolVal = consolRaw * effSc;

        let parentVal: number | undefined;
        let subsSum = 0;
        let anyEntityFound = false;
        const refs: ConsolidationCellRef[] = [];

        for (const e of entityCols) {
          const cell = grid.get(`${r}:${e.col}`);
          if (!cell) continue;
          const num = getNumericFromCell(cell);
          if (num === null) continue;
          anyEntityFound = true;
          const scaled = num * effSc;
          if (e.isParent) parentVal = scaled;
          else subsSum += scaled;
          refs.push({ sheet: sheet.name, address: cell.address, label: `${label} (${e.label})` });
        }

        let elimSignedSum = 0;
        let elimDrSum = 0;
        let elimCrSum = 0;
        let anyElimFound = false;
        for (const el of layout.elimCols) {
          const cell = grid.get(`${r}:${el.col}`);
          if (!cell) continue;
          const num = getNumericFromCell(cell);
          if (num === null) continue;
          anyElimFound = true;
          elimSignedSum += num * effSc;
          refs.push({ sheet: sheet.name, address: cell.address, label: `${label} (${el.label})` });
        }
        for (const el of layout.elimDrCols) {
          const cell = grid.get(`${r}:${el.col}`);
          if (!cell) continue;
          const num = getNumericFromCell(cell);
          if (num === null) continue;
          anyElimFound = true;
          elimDrSum += Math.abs(num * effSc);
          refs.push({ sheet: sheet.name, address: cell.address, label: `${label} (${el.label})` });
        }
        for (const el of layout.elimCrCols) {
          const cell = grid.get(`${r}:${el.col}`);
          if (!cell) continue;
          const num = getNumericFromCell(cell);
          if (num === null) continue;
          anyElimFound = true;
          elimCrSum += Math.abs(num * effSc);
          refs.push({ sheet: sheet.name, address: cell.address, label: `${label} (${el.label})` });
        }
        if (!anyEntityFound && !anyElimFound) continue;

        pathAConsumedRows.add(r);
        refs.push({ sheet: sheet.name, address: consolCell.address, label: `${label} (${layout.consolLabel})` });
        const preElim = (parentVal ?? 0) + subsSum;
        // RT37-04: Net paired Debit/Credit elimination columns cleanly by natural balance!
        let elimNet = elimSignedSum;
        if (hasDrCrElims) {
          const creditNormal = isCreditNormalAccount(label);
          const isNegExpense = !creditNormal && preElim < 0;
          elimNet += creditNormal || isNegExpense ? elimCrSum - elimDrSum : elimDrSum - elimCrSum;
        } else {
          elimNet += elimDrSum + elimCrSum;
        }
        const expectedConsol = preElim + elimNet;
        const diff = Math.abs(consolVal - expectedConsol);
        const passed = diff <= rowTol;

        rollupLines.push({
          sheet: sheet.name,
          currency: sheetCurrency,
          lineItem: label,
          parentValue: parentVal,
          subsidiariesTotal: subsSum,
          eliminationsValue: anyElimFound ? elimNet : undefined,
          expectedConsolidated: expectedConsol,
          reportedConsolidated: consolVal,
          variance: consolVal - expectedConsol,
          status: passed ? "PASS" : "FAIL",
          refs,
        });

        pushCheck({
          kind: "CONSOL_ROLLUP_PROOF",
          sheet: sheet.name,
          title: passed
            ? `Consolidating Roll-Up Proof: ${label}`
            : `Consolidating Roll-Up Break: ${label}`,
          status: passed ? "PASS" : "FAIL",
          severity: passed ? "GREEN" : "RED",
          expectedValue: expectedConsol,
          actualValue: consolVal,
          formattedExpected: fmtCurrency(expectedConsol, sheetCurrency),
          formattedActual: fmtCurrency(consolVal, sheetCurrency),
          detail: passed
            ? `Parent + Subsidiaries + Eliminations (${fmtCurrency(expectedConsol, sheetCurrency)}) ties to Consolidated ${label} (${fmtCurrency(consolVal, sheetCurrency)}).`
            : `Parent + Subsidiaries + Eliminations equals ${fmtCurrency(expectedConsol, sheetCurrency)}, but Consolidated ${label} reports ${fmtCurrency(consolVal, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs,
        });

        // Intercompany must-eliminate-to-zero check on Consolidated column!
        const elimKind = isEliminationMustZeroRow(label);
        if (elimKind) {
          const preElimSum = preElim;
          const zeroPass = Math.abs(consolVal) <= rowTol;
          pushCheck({
            kind: "CONSOL_ELIM_PROOF",
            sheet: sheet.name,
            title: zeroPass
              ? `Intercompany Full Elimination Proof: ${label}`
              : `Uneliminated Intercompany Balance Break: ${label}`,
            status: zeroPass ? "PASS" : "FAIL",
            severity: zeroPass ? "GREEN" : "RED",
            expectedValue: 0,
            actualValue: consolVal,
            formattedExpected: fmtCurrency(0, sheetCurrency),
            formattedActual: fmtCurrency(consolVal, sheetCurrency),
            detail: zeroPass
              ? `Consolidated "${label}" fully eliminates to ${fmtCurrency(0, sheetCurrency)} (pre-elimination balance ${fmtCurrency(preElimSum, sheetCurrency)}).`
              : `Consolidated "${label}" retains residual balance of ${fmtCurrency(consolVal, sheetCurrency)}; ASC 810-10-45-1 requires 100% elimination of intercompany balances.`,
            refs,
          });
          if (elimKind === "IC_REC") {
            icRecPreElim = icRecPreElim ? { val: icRecPreElim.val + preElimSum, refs: [...icRecPreElim.refs, ...refs] } : { val: preElimSum, refs: [...refs] };
          }
          if (elimKind === "IC_PAY") {
            icPayPreElim = icPayPreElim ? { val: icPayPreElim.val + preElimSum, refs: [...icPayPreElim.refs, ...refs] } : { val: preElimSum, refs: [...refs] };
          }
          if (elimKind === "IC_REV") {
            icRevPreElim = icRevPreElim ? { val: icRevPreElim.val + preElimSum, refs: [...icRevPreElim.refs, ...refs] } : { val: preElimSum, refs: [...refs] };
          }
          if (elimKind === "IC_EXP") {
            icExpPreElim = icExpPreElim ? { val: icExpPreElim.val + preElimSum, refs: [...icExpPreElim.refs, ...refs] } : { val: preElimSum, refs: [...refs] };
          }
        }

        // Capture Consolidated Balance Sheet totals for accounting identity check
        const lowLabel = label.toLowerCase();
        if (/^total\s+assets\b/i.test(lowLabel)) {
          consolTotalAssets = { val: consolVal, ref: { sheet: sheet.name, address: consolCell.address, label } };
        } else if (/^total\s+liabilities\s*(?:and|&)\s*(?:stockholders'?|shareholders'?|total)?\s*equity\b/i.test(lowLabel)) {
          consolTotalLiabEq = { val: consolVal, ref: { sheet: sheet.name, address: consolCell.address, label } };
        } else if (/^total\s+liabilities\b/i.test(lowLabel)) {
          consolTotalLiab = { val: consolVal, ref: { sheet: sheet.name, address: consolCell.address, label } };
        } else if (/^total\s+(?:stockholders'?\s+|shareholders'?\s+)?equity\b/i.test(lowLabel)) {
          consolTotalEquity = { val: consolVal, ref: { sheet: sheet.name, address: consolCell.address, label } };
        }
      }

      // Intercompany Symmetry Checks (IC Receivables vs IC Payables; IC Revenue vs IC COGS/Expense)
      if (icRecPreElim && icPayPreElim) {
        const diff = Math.abs(Math.abs(icRecPreElim.val) - Math.abs(icPayPreElim.val));
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONSOL_ELIM_PROOF",
          sheet: sheet.name,
          title: ok ? "Intercompany Receivables / Payables Symmetry Proof" : "Asymmetric Intercompany Receivables / Payables Break",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: Math.abs(icRecPreElim.val),
          actualValue: Math.abs(icPayPreElim.val),
          formattedExpected: fmtCurrency(Math.abs(icRecPreElim.val), sheetCurrency),
          formattedActual: fmtCurrency(Math.abs(icPayPreElim.val), sheetCurrency),
          detail: ok
            ? `Pre-elimination IC Receivables (${fmtCurrency(Math.abs(icRecPreElim.val), sheetCurrency)}) matches IC Payables (${fmtCurrency(Math.abs(icPayPreElim.val), sheetCurrency)}).`
            : `Pre-elimination IC Receivables (${fmtCurrency(Math.abs(icRecPreElim.val), sheetCurrency)}) diverges from IC Payables (${fmtCurrency(Math.abs(icPayPreElim.val), sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)} (check in-transit items or FX mismatch).`,
          refs: [...icRecPreElim.refs, ...icPayPreElim.refs],
        });
      }
      if (icRevPreElim && icExpPreElim) {
        const diff = Math.abs(Math.abs(icRevPreElim.val) - Math.abs(icExpPreElim.val));
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONSOL_ELIM_PROOF",
          sheet: sheet.name,
          title: ok ? "Intercompany Revenue / Expense Symmetry Proof" : "Asymmetric Intercompany Revenue / Expense Break",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: Math.abs(icRevPreElim.val),
          actualValue: Math.abs(icExpPreElim.val),
          formattedExpected: fmtCurrency(Math.abs(icRevPreElim.val), sheetCurrency),
          formattedActual: fmtCurrency(Math.abs(icExpPreElim.val), sheetCurrency),
          detail: ok
            ? `Pre-elimination IC Revenue (${fmtCurrency(Math.abs(icRevPreElim.val), sheetCurrency)}) matches IC COGS/Expense (${fmtCurrency(Math.abs(icExpPreElim.val), sheetCurrency)}).`
            : `Pre-elimination IC Revenue (${fmtCurrency(Math.abs(icRevPreElim.val), sheetCurrency)}) diverges from IC COGS/Expense (${fmtCurrency(Math.abs(icExpPreElim.val), sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)}.`,
          refs: [...icRevPreElim.refs, ...icExpPreElim.refs],
        });
      }

      // Consolidated Balance Sheet Identity Proof (RT37-09: support BOTH positive-credit AND trial-balance negative-credit sign conventions!)
      if (consolTotalAssets && (consolTotalLiabEq || (consolTotalLiab && consolTotalEquity))) {
        const rhsVal = consolTotalLiabEq
          ? consolTotalLiabEq.val
          : consolTotalLiab!.val + consolTotalEquity!.val;
        const rhsRefs = consolTotalLiabEq
          ? [consolTotalLiabEq.ref]
          : [consolTotalLiab!.ref, consolTotalEquity!.ref];
        const isTrialBalanceCreditNeg =
          consolTotalAssets.val > moneyTol &&
          rhsVal < -moneyTol &&
          (consolTotalLiabEq !== null || ((consolTotalLiab?.val ?? 0) <= moneyTol && (consolTotalEquity?.val ?? 0) <= moneyTol));
        const effectiveRhs = isTrialBalanceCreditNeg ? -rhsVal : rhsVal;
        const diff = Math.abs(consolTotalAssets.val - effectiveRhs);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONSOL_ROLLUP_PROOF",
          sheet: sheet.name,
          title: ok ? "Consolidated Balance Sheet Identity (Assets = Liabilities + Equity)" : "Consolidated Balance Sheet Out-of-Balance Break",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: effectiveRhs,
          actualValue: consolTotalAssets.val,
          formattedExpected: fmtCurrency(effectiveRhs, sheetCurrency),
          formattedActual: fmtCurrency(consolTotalAssets.val, sheetCurrency),
          detail: ok
            ? `Consolidated Total Assets (${fmtCurrency(consolTotalAssets.val, sheetCurrency)}) ties to Total Liabilities + Equity (${fmtCurrency(effectiveRhs, sheetCurrency)}).`
            : `Consolidated Total Assets (${fmtCurrency(consolTotalAssets.val, sheetCurrency)}) diverges from Total Liabilities + Equity (${fmtCurrency(effectiveRhs, sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)}.`,
          refs: [consolTotalAssets.ref, ...rhsRefs],
        });
      }
      // RT37-05: Do NOT `continue`! Allow Path B below to audit any NCI / Equity-Method sections placed beneath the Consolidating Worksheet on the same sheet!
    }

    // ── PATH B: Multi-Period NCI Rollforward, Unrealized IC Profit & ASC 323 Equity-Method Schedule ──
    const sheetContext = detectSectionHint(bannerText) ?? "DEFAULT";
    let headerRow = -1;
    let periods: Array<{ col: number; label: string }> = [];
    for (let r = 1; r <= Math.min(maxRow, 15); r++) {
      if (layout && r === layout.headerRow) continue;
      const rowPeriods: Array<{ col: number; label: string }> = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 40); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const num = getNumericFromCell(cell);
        const str = getStringFromCell(cell);
        if (num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str) {
          rowPeriods.push({ col: c, label: `FY ${num}` });
        } else if (str && isLikelyPeriodHeader(str)) {
          rowPeriods.push({ col: c, label: str });
        }
      }
      if (rowPeriods.length > periods.length) {
        periods = rowPeriods;
        headerRow = r;
      }
    }
    if (periods.length === 0) {
      const colCounts = new Map<number, number>();
      for (let r = 1; r <= Math.min(maxRow, 200); r++) {
        if (pathAConsumedRows.has(r) || (layout && r === layout.headerRow)) continue;
        const c1 = grid.get(`${r}:${labelCol}`);
        if (!c1 || !getStringFromCell(c1)) continue;
        for (let c = labelCol + 1; c <= Math.min(maxCol, 20); c++) {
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

    const seriesByCol = new Map<number, Map<ConsolSeriesKey, ExtractedConsolCell>>();
    const errorCellsByCol = new Map<number, Map<ConsolSeriesKey, { errCode: string; label: string; ref: ConsolidationCellRef }>>();
    const rowMaxAbsUnformattedByKey = new Map<ConsolSeriesKey, number>();
    const rowHasPctLabelByKey = new Map<ConsolSeriesKey, boolean>();
    const balanceConflicts: Array<{
      period: string;
      labelA: string;
      valA: number;
      labelB: string;
      valB: number;
      refA: ConsolidationCellRef;
      refB: ConsolidationCellRef;
    }> = [];
    const matchedKeys = new Set<ConsolSeriesKey>();
    let sectionHint: ConsolSectionHint = sheetContext;
    // RT37-11: Accept explicit NCI / Equity-Method sheet-title context (already guarded against Affiliate Marketing!)
    let hasExplicitAnchor = sheetContext === "NCI" || sheetContext === "EQUITY_METHOD";

    for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 400); r++) {
      if (pathAConsumedRows.has(r) || (layout && r === layout.headerRow)) continue;
      const c1 = grid.get(`${r}:${labelCol}`);
      const label = c1 ? getStringFromCell(c1) : "";
      if (!label) continue;

      const hasNumeric = periods.some((p) => {
        const cell = grid.get(`${r}:${p.col}`);
        return cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null);
      });
      const sec = detectSectionHint(label);
      if (sec && !hasNumeric) {
        sectionHint = sec;
        continue;
      }

      const key = classifyConsolLabel(label, sectionHint, sheetContext);
      if (!key) continue;

      if (isConsolidationSpecificRowLabel(label)) hasExplicitAnchor = true;

      const rowSc = detectUnitScaleFromText(label);
      const effSc = rowSc !== 1 ? rowSc : sheetScale;
      const isBpsLabel = /\b(?:bps|basis\s+points?)\b/i.test(label);
      const hasExplicitPctLabel = !/%\s*of\b/i.test(label) && (/\(%\)|\b(?:percent|pct)\b|%\s*$/i.test(label));
      if (PCT_KEYS.has(key) && hasExplicitPctLabel) rowHasPctLabelByKey.set(key, true);

      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell) continue;
        const errCode = getCellErrorString(cell);
        if (errCode) {
          let ce = errorCellsByCol.get(p.col);
          if (!ce) {
            ce = new Map();
            errorCellsByCol.set(p.col, ce);
          }
          ce.set(key, { errCode, label, ref: { sheet: sheet.name, address: cell.address, label } });
          matchedKeys.add(key);
          continue;
        }
        const num = getNumericFromCell(cell);
        if (num === null) continue;
        const pctFmt = isPercentFormatCode(cell.numFmt);
        const val = PCT_KEYS.has(key) ? num : num * effSc;

        if (PCT_KEYS.has(key) && !pctFmt && !isBpsLabel) {
          const prev = rowMaxAbsUnformattedByKey.get(key) ?? 0;
          if (Math.abs(num) > prev) rowMaxAbsUnformattedByKey.set(key, Math.abs(num));
        }

        let colMap = seriesByCol.get(p.col);
        if (!colMap) {
          colMap = new Map();
          seriesByCol.set(p.col, colMap);
        }
        const existing = colMap.get(key);
        if (!existing) {
          colMap.set(key, {
            value: val,
            rawNumber: num,
            scale: PCT_KEYS.has(key) ? 1 : effSc,
            isPercentFmt: pctFmt,
            isBpsLabel,
            hasExplicitPctLabel,
            label,
            ref: { sheet: sheet.name, address: cell.address, label },
          });
          matchedKeys.add(key);
        } else if (BALANCE_CONFLICT_KEYS.has(key) && Math.abs(existing.value - val) > Math.max(1, effSc * 0.01)) {
          balanceConflicts.push({
            period: p.label,
            labelA: existing.label,
            valA: existing.value,
            labelB: label,
            valB: val,
            refA: existing.ref,
            refB: { sheet: sheet.name, address: cell.address, label },
          });
        }
      }
    }

    if (!hasExplicitAnchor || matchedKeys.size < 2) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = sheetCurrency;
    seenCurrencies.add(sheetCurrency);
    if (primaryStandard === "ASC 810 / ASC 323 / IFRS 10" && sheetStd !== "ASC 810 / ASC 323 / IFRS 10") {
      primaryStandard = sheetStd;
    }

    for (const conf of balanceConflicts) {
      pushCheck({
        kind: "CONSOL_NCI_ROLLFORWARD_PROOF",
        sheet: sheet.name,
        period: conf.period,
        title: `Conflicting Consolidation Balance Rows "${conf.labelA}" vs "${conf.labelB}" (${conf.period})`,
        status: "WARNING",
        severity: "AMBER",
        expectedValue: conf.valA,
        actualValue: conf.valB,
        formattedExpected: fmtCurrency(conf.valA, sheetCurrency),
        formattedActual: fmtCurrency(conf.valB, sheetCurrency),
        detail: `"${conf.labelA}" (${fmtCurrency(conf.valA, sheetCurrency)}) conflicts with "${conf.labelB}" (${fmtCurrency(conf.valB, sheetCurrency)}) in ${conf.period}.`,
        refs: [conf.refA, conf.refB],
      });
    }

    const icGmMax = rowMaxAbsUnformattedByKey.get("IC_GROSS_MARGIN_PCT") ?? 0;
    const icGmHasPct = rowHasPctLabelByKey.get("IC_GROSS_MARGIN_PCT") ?? false;
    const nciPctMax = rowMaxAbsUnformattedByKey.get("NCI_OWNERSHIP_PCT") ?? 0;
    const nciPctHasPct = rowHasPctLabelByKey.get("NCI_OWNERSHIP_PCT") ?? false;
    const emPctMax = rowMaxAbsUnformattedByKey.get("EM_OWNERSHIP_PCT") ?? 0;
    const emPctHasPct = rowHasPctLabelByKey.get("EM_OWNERSHIP_PCT") ?? false;

    const timeline: Array<{
      period: string;
      parsed: NonNullable<ReturnType<typeof parsePureTemporalPeriod>>;
      begNci?: ExtractedConsolCell;
      endNci?: ExtractedConsolCell;
      begEm?: ExtractedConsolCell;
      endEm?: ExtractedConsolCell;
    }> = [];
    const seenTemporalKeys = new Set<string>();

    for (const pInfo of periods) {
      const col = pInfo.col;
      const period = pInfo.label;
      const m = seriesByCol.get(col) ?? new Map<ConsolSeriesKey, ExtractedConsolCell>();
      const errs = errorCellsByCol.get(col) ?? new Map<ConsolSeriesKey, { errCode: string; label: string; ref: ConsolidationCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "CONSOL_EVAL_ERROR",
          sheet: sheet.name,
          period,
          title: `Formula Error on ${eInfo.label} (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "Finite numeric value",
          formattedActual: eInfo.errCode,
          detail: `Cell ${sheet.name}!${eInfo.ref.address} ("${eInfo.label}") evaluated to Excel error ${eInfo.errCode}.`,
          refs: [eInfo.ref],
        });
      }

      const hasErr = (...keys: ConsolSeriesKey[]) => keys.some((k) => errs.has(k));
      const icGmCell = m.get("IC_GROSS_MARGIN_PCT");
      const icGmNorm = icGmCell ? normalizeRateValue(icGmCell, icGmMax, icGmHasPct) : undefined;
      const nciPctCell = m.get("NCI_OWNERSHIP_PCT");
      const nciPctNorm = nciPctCell ? normalizeRateValue(nciPctCell, nciPctMax, nciPctHasPct) : undefined;
      const emPctCell = m.get("EM_OWNERSHIP_PCT");
      const emPctNorm = emPctCell ? normalizeRateValue(emPctCell, emPctMax, emPctHasPct) : undefined;

      const snapRefs: ConsolidationCellRef[] = [];
      for (const v of m.values()) snapRefs.push(v.ref);

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        icReceivables: m.get("IC_RECEIVABLES")?.value,
        icPayables: m.get("IC_PAYABLES")?.value,
        icRevenue: m.get("IC_REVENUE")?.value,
        icExpense: m.get("IC_EXPENSE")?.value,
        icEndingInventory: m.get("IC_ENDING_INVENTORY")?.value,
        icGrossMarginPct: icGmNorm,
        unrealizedIcProfit: m.get("UNREALIZED_IC_PROFIT")?.value,
        consolidatedNetIncome: m.get("CONSOL_NET_INCOME")?.value,
        parentNetIncome: m.get("PARENT_NET_INCOME")?.value,
        subsidiaryNetIncome: m.get("SUBSIDIARY_NET_INCOME")?.value,
        nciOwnershipPct: nciPctNorm,
        begNci: m.get("BEG_NCI")?.value,
        nciNetIncome: m.get("NCI_NET_INCOME")?.value,
        nciOci: m.get("NCI_OCI")?.value,
        nciDividends: m.get("NCI_DIVIDENDS")?.value,
        nciAcquisitions: m.get("NCI_ACQUISITIONS")?.value,
        nciDisposals: m.get("NCI_DISPOSALS")?.value,
        nciFxOther: m.get("NCI_FX_OTHER")?.value,
        endNci: m.get("END_NCI")?.value,
        begEquityMethod: m.get("BEG_EM")?.value,
        emContributions: m.get("EM_CONTRIBUTIONS")?.value,
        affiliateNetIncome: m.get("AFFILIATE_NET_INCOME")?.value,
        emOwnershipPct: emPctNorm,
        emShareOfEarnings: m.get("EM_SHARE_EARNINGS")?.value,
        emShareOfOci: m.get("EM_SHARE_OCI")?.value,
        emDividendsReceived: m.get("EM_DIVIDENDS_RECEIVED")?.value,
        emBasisAmortization: m.get("EM_BASIS_AMORT")?.value,
        emImpairmentDisposals: m.get("EM_IMPAIRMENT_DISPOSALS")?.value,
        emFxOther: m.get("EM_FX_OTHER")?.value,
        endEquityMethod: m.get("END_EM")?.value,
        refs: snapRefs,
      });

      const parsedP = parsePureTemporalPeriod(period);
      if (parsedP) {
        const tk = `${parsedP.granularity}:${parsedP.seq}`;
        if (seenTemporalKeys.has(tk)) {
          warnings.push(`Duplicate temporal period header "${period}" detected on sheet "${sheet.name}"; carryforward continuity verified on the first occurrence.`);
        } else {
          seenTemporalKeys.add(tk);
          timeline.push({
            period,
            parsed: parsedP,
            begNci: m.get("BEG_NCI"),
            endNci: m.get("END_NCI"),
            begEm: m.get("BEG_EM"),
            endEm: m.get("END_EM"),
          });
        }
      }

      // ── CHECK 2B: Standalone Intercompany Symmetry & ASC 810-10-45-1 Unrealized Profit in Inventory ──
      const icRec = m.get("IC_RECEIVABLES");
      const icPay = m.get("IC_PAYABLES");
      if (!hasErr("IC_RECEIVABLES", "IC_PAYABLES") && icRec && icPay) {
        const diff = Math.abs(Math.abs(icRec.value) - Math.abs(icPay.value));
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONSOL_ELIM_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `Intercompany Receivables / Payables Symmetry (${period})`
            : `Asymmetric Intercompany Receivables / Payables Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: Math.abs(icRec.value),
          actualValue: Math.abs(icPay.value),
          formattedExpected: fmtCurrency(Math.abs(icRec.value), sheetCurrency),
          formattedActual: fmtCurrency(Math.abs(icPay.value), sheetCurrency),
          detail: ok
            ? `IC Receivables (${fmtCurrency(Math.abs(icRec.value), sheetCurrency)}) matches IC Payables (${fmtCurrency(Math.abs(icPay.value), sheetCurrency)}).`
            : `IC Receivables (${fmtCurrency(Math.abs(icRec.value), sheetCurrency)}) diverges from IC Payables (${fmtCurrency(Math.abs(icPay.value), sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)}.`,
          refs: [icRec.ref, icPay.ref],
        });
      }

      const icRev = m.get("IC_REVENUE");
      const icExp = m.get("IC_EXPENSE");
      if (!hasErr("IC_REVENUE", "IC_EXPENSE") && icRev && icExp) {
        const diff = Math.abs(Math.abs(icRev.value) - Math.abs(icExp.value));
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONSOL_ELIM_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `Intercompany Revenue / Expense Symmetry (${period})`
            : `Asymmetric Intercompany Revenue / Expense Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: Math.abs(icRev.value),
          actualValue: Math.abs(icExp.value),
          formattedExpected: fmtCurrency(Math.abs(icRev.value), sheetCurrency),
          formattedActual: fmtCurrency(Math.abs(icExp.value), sheetCurrency),
          detail: ok
            ? `IC Revenue (${fmtCurrency(Math.abs(icRev.value), sheetCurrency)}) matches IC COGS/Expense (${fmtCurrency(Math.abs(icExp.value), sheetCurrency)}).`
            : `IC Revenue (${fmtCurrency(Math.abs(icRev.value), sheetCurrency)}) diverges from IC COGS/Expense (${fmtCurrency(Math.abs(icExp.value), sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)}.`,
          refs: [icRev.ref, icExp.ref],
        });
      }

      const icInv = m.get("IC_ENDING_INVENTORY");
      const unrProf = m.get("UNREALIZED_IC_PROFIT");
      if (!hasErr("IC_ENDING_INVENTORY", "IC_GROSS_MARGIN_PCT", "UNREALIZED_IC_PROFIT")) {
        if (icInv && icInv.value < -moneyTol) {
          pushCheck({
            kind: "CONSOL_ELIM_PROOF",
            sheet: sheet.name,
            period,
            title: `Negative Intercompany Ending Inventory (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: icInv.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(icInv.value, sheetCurrency),
            detail: `Ending Intercompany Inventory (${fmtCurrency(icInv.value, sheetCurrency)}) cannot be negative.`,
            refs: [icInv.ref],
          });
        }
        if (icGmCell && icGmNorm !== undefined && (icGmNorm < -1e-6 || icGmNorm > 1.0 + 1e-6)) {
          pushCheck({
            kind: "CONSOL_ELIM_PROOF",
            sheet: sheet.name,
            period,
            title: `Invalid Intercompany Gross Margin % (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0.3,
            actualValue: icGmNorm,
            formattedExpected: "[0%, 100%]",
            formattedActual: fmtPct(icGmNorm),
            detail: `Intercompany Gross Margin ${fmtPct(icGmNorm)} is outside valid bounds [0%, 100%].`,
            refs: [icGmCell.ref],
          });
        } else if (icInv && icInv.value >= -moneyTol && icGmCell && icGmNorm !== undefined && unrProf) {
          const expUnr = icInv.value * icGmNorm;
          const actualMag = Math.abs(unrProf.value);
          const diff = Math.abs(actualMag - expUnr);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CONSOL_ELIM_PROOF",
            sheet: sheet.name,
            period,
            title: ok
              ? `ASC 810-10-45-1 Unrealized Intercompany Profit in Inventory (${period})`
              : `Unrealized Intercompany Profit in Inventory Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expUnr,
            actualValue: actualMag,
            formattedExpected: fmtCurrency(expUnr, sheetCurrency),
            formattedActual: fmtCurrency(actualMag, sheetCurrency),
            detail: ok
              ? `Unrealized IC Profit (${fmtCurrency(actualMag, sheetCurrency)}) ties to Ending IC Inventory (${fmtCurrency(icInv.value, sheetCurrency)}) × IC Gross Margin (${fmtPct(icGmNorm)}).`
              : `Expected Unrealized IC Profit ${fmtCurrency(expUnr, sheetCurrency)} (${fmtCurrency(icInv.value, sheetCurrency)} × ${fmtPct(icGmNorm)}), but schedule reports ${fmtCurrency(actualMag, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
            refs: [icInv.ref, icGmCell.ref, unrProf.ref],
          });
        }
      }

      // ── CHECK 3: ASC 810 / IFRS 10 Net Income Attribution & NCI Rollforward ──
      const consolNi = m.get("CONSOL_NET_INCOME");
      const parentNi = m.get("PARENT_NET_INCOME");
      const nciNi = m.get("NCI_NET_INCOME");
      if (!hasErr("CONSOL_NET_INCOME", "PARENT_NET_INCOME", "NCI_NET_INCOME") && consolNi && parentNi && nciNi) {
        const expConsolNi = parentNi.value + nciNi.value;
        const diff = Math.abs(consolNi.value - expConsolNi);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "CONSOL_NCI_ROLLFORWARD_PROOF",
          sheet: sheet.name,
          period,
          title: ok
            ? `ASC 810-10-45-20 Consolidated Net Income Attribution (${period})`
            : `Consolidated Net Income Attribution Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expConsolNi,
          actualValue: consolNi.value,
          formattedExpected: fmtCurrency(expConsolNi, sheetCurrency),
          formattedActual: fmtCurrency(consolNi.value, sheetCurrency),
          detail: ok
            ? `Parent Net Income (${fmtCurrency(parentNi.value, sheetCurrency)}) + NCI Net Income (${fmtCurrency(nciNi.value, sheetCurrency)}) ties to Consolidated Net Income (${fmtCurrency(consolNi.value, sheetCurrency)}).`
            : `Parent + NCI Net Income equals ${fmtCurrency(expConsolNi, sheetCurrency)}, but Consolidated Net Income reports ${fmtCurrency(consolNi.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [parentNi.ref, nciNi.ref, consolNi.ref],
        });
      }

      const subNi = m.get("SUBSIDIARY_NET_INCOME");
      if (!hasErr("SUBSIDIARY_NET_INCOME", "NCI_OWNERSHIP_PCT", "NCI_NET_INCOME")) {
        if (nciPctCell && nciPctNorm !== undefined && (nciPctNorm <= 0 || nciPctNorm >= 1.0)) {
          pushCheck({
            kind: "CONSOL_NCI_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: `Invalid NCI Ownership Percentage (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0.2,
            actualValue: nciPctNorm,
            formattedExpected: "(0%, 100%)",
            formattedActual: fmtPct(nciPctNorm),
            detail: `NCI ownership percentage ${fmtPct(nciPctNorm)} must be strictly inside (0%, 100%).`,
            refs: [nciPctCell.ref],
          });
        } else {
          if (nciPctCell && nciPctNorm !== undefined && nciPctNorm > 0.5 + 1e-6) {
            pushCheck({
              kind: "CONSOL_NCI_ROLLFORWARD_PROOF",
              sheet: sheet.name,
              period,
              title: `NCI Ownership Exceeds 50% — Confirm VIE Consolidation Basis (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.5,
              actualValue: nciPctNorm,
              formattedExpected: "<= 50.00% (Voting Interest Model)",
              formattedActual: fmtPct(nciPctNorm),
              detail: `NCI holds ${fmtPct(nciPctNorm)} (>50%); confirm primary-beneficiary VIE consolidation under ASC 810-10-25-38A.`,
              refs: [nciPctCell.ref],
            });
          }
          if (subNi && nciPctCell && nciPctNorm !== undefined && nciNi) {
            // RT37-07: Support BOTH downstream (`Sub NI * NCI %`) AND upstream (`(Sub NI - Unrealized IC Profit) * NCI %`) per ASC 810-10-45-18!
            const expDownstream = subNi.value * nciPctNorm;
            const expUpstream = unrProf ? (subNi.value - Math.abs(unrProf.value)) * nciPctNorm : undefined;
            const diffDown = Math.abs(nciNi.value - expDownstream);
            const diffUp = expUpstream !== undefined ? Math.abs(nciNi.value - expUpstream) : Infinity;
            const usedUpstream = expUpstream !== undefined && diffUp < diffDown;
            const bestExp = usedUpstream ? expUpstream! : expDownstream;
            const bestDiff = Math.min(diffDown, diffUp);
            const ok = bestDiff <= moneyTol;
            pushCheck({
              kind: "CONSOL_NCI_ROLLFORWARD_PROOF",
              sheet: sheet.name,
              period,
              title: ok
                ? `NCI Share of Subsidiary Net Income Proof (${period})`
                : `NCI Share of Subsidiary Net Income Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: bestExp,
              actualValue: nciNi.value,
              formattedExpected: fmtCurrency(bestExp, sheetCurrency),
              formattedActual: fmtCurrency(nciNi.value, sheetCurrency),
              detail: ok
                ? `NCI Net Income (${fmtCurrency(nciNi.value, sheetCurrency)}) ties to ${usedUpstream ? `(Subsidiary NI ${fmtCurrency(subNi.value, sheetCurrency)} − Upstream Unrealized IC Profit ${fmtCurrency(Math.abs(unrProf!.value), sheetCurrency)})` : `Subsidiary Net Income (${fmtCurrency(subNi.value, sheetCurrency)})`} × NCI % (${fmtPct(nciPctNorm)}).`
                : `Expected NCI Net Income ${fmtCurrency(bestExp, sheetCurrency)} (${fmtCurrency(subNi.value, sheetCurrency)} × ${fmtPct(nciPctNorm)}), but schedule reports ${fmtCurrency(nciNi.value, sheetCurrency)} (variance ${fmtCurrency(bestDiff, sheetCurrency)}).`,
              refs: [subNi.ref, nciPctCell.ref, nciNi.ref, ...(usedUpstream && unrProf ? [unrProf.ref] : [])],
            });
          }
        }
      }

      const begNci = m.get("BEG_NCI");
      const nciOci = m.get("NCI_OCI");
      const nciDiv = m.get("NCI_DIVIDENDS");
      const nciAcq = m.get("NCI_ACQUISITIONS");
      const nciDisp = m.get("NCI_DISPOSALS");
      const nciFx = m.get("NCI_FX_OTHER");
      const endNci = m.get("END_NCI");
      if (!hasErr("BEG_NCI", "NCI_NET_INCOME", "NCI_OCI", "NCI_DIVIDENDS", "NCI_ACQUISITIONS", "NCI_DISPOSALS", "NCI_FX_OTHER", "END_NCI")) {
        if (begNci && endNci && (nciNi || nciOci || nciDiv || nciAcq || nciDisp || nciFx)) {
          const expEndNci =
            begNci.value +
            (nciNi?.value ?? 0) +
            (nciOci?.value ?? 0) +
            outflowImpact(nciDiv) +
            (nciAcq?.value ?? 0) +
            outflowImpact(nciDisp) +
            (nciFx?.value ?? 0);
          const diff = Math.abs(endNci.value - expEndNci);
          const ok = diff <= moneyTol;
          const refs = [begNci, nciNi, nciOci, nciDiv, nciAcq, nciDisp, nciFx, endNci]
            .filter((x): x is ExtractedConsolCell => Boolean(x))
            .map((x) => x.ref);
          pushCheck({
            kind: "CONSOL_NCI_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period,
            title: ok
              ? `ASC 810 Non-Controlling Interest (NCI) Rollforward (${period})`
              : `ASC 810 NCI Rollforward Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expEndNci,
            actualValue: endNci.value,
            formattedExpected: fmtCurrency(expEndNci, sheetCurrency),
            formattedActual: fmtCurrency(endNci.value, sheetCurrency),
            detail: ok
              ? `Beg NCI (${fmtCurrency(begNci.value, sheetCurrency)}) + Activity ties to Ending NCI (${fmtCurrency(endNci.value, sheetCurrency)}).`
              : `Expected Ending NCI ${fmtCurrency(expEndNci, sheetCurrency)}, but schedule reports ${fmtCurrency(endNci.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
            refs,
          });
        }
      }

      // ── CHECK 4: ASC 323 / IAS 28 Equity-Method Investments Rollforward & Share of Earnings ──
      const affNi = m.get("AFFILIATE_NET_INCOME");
      const emEarn = m.get("EM_SHARE_EARNINGS");
      const emAmort = m.get("EM_BASIS_AMORT");
      let emEarnAlreadyNetOfAmort = false;
      if (!hasErr("AFFILIATE_NET_INCOME", "EM_OWNERSHIP_PCT", "EM_SHARE_EARNINGS", "EM_BASIS_AMORT")) {
        if (emPctCell && emPctNorm !== undefined && (emPctNorm <= 0 || emPctNorm >= 1.0)) {
          pushCheck({
            kind: "CONSOL_EQUITY_METHOD_PROOF",
            sheet: sheet.name,
            period,
            title: `Invalid Equity-Method Ownership Percentage (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0.3,
            actualValue: emPctNorm,
            formattedExpected: "(0%, 100%)",
            formattedActual: fmtPct(emPctNorm),
            detail: `Equity-method ownership percentage ${fmtPct(emPctNorm)} must be strictly inside (0%, 100%).`,
            refs: [emPctCell.ref],
          });
        } else {
          if (emPctCell && emPctNorm !== undefined && (emPctNorm < 0.2 - 1e-6 || emPctNorm > 0.5 + 1e-6)) {
            pushCheck({
              kind: "CONSOL_EQUITY_METHOD_PROOF",
              sheet: sheet.name,
              period,
              title: `ASC 323 Significant Influence Ownership Band Watch (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.3,
              actualValue: emPctNorm,
              formattedExpected: "[20.00%, 50.00%]",
              formattedActual: fmtPct(emPctNorm),
              detail: `Ownership stake ${fmtPct(emPctNorm)} is outside the standard ASC 323 / IAS 28 [20%, 50%] significant influence presumption; document board/participating-rights assessment.`,
              refs: [emPctCell.ref],
            });
          }
          if (affNi && emPctCell && emPctNorm !== undefined && emEarn) {
            const expGross = affNi.value * emPctNorm;
            const expNet = expGross + outflowImpact(emAmort);
            const diffGross = Math.abs(emEarn.value - expGross);
            const diffNet = Math.abs(emEarn.value - expNet);
            // RT37-01: Track whether Equity in Earnings is ALREADY net of Basis Difference Amortization so Rollforward NEVER double-subtracts it!
            emEarnAlreadyNetOfAmort = Boolean(emAmort && diffNet < diffGross && diffNet <= moneyTol);
            const bestDiff = Math.min(diffGross, diffNet);
            const bestExp = diffGross <= diffNet ? expGross : expNet;
            const ok = bestDiff <= moneyTol;
            pushCheck({
              kind: "CONSOL_EQUITY_METHOD_PROOF",
              sheet: sheet.name,
              period,
              title: ok
                ? `ASC 323 Equity in Earnings of Affiliates Proof (${period})`
                : `ASC 323 Equity in Earnings of Affiliates Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: bestExp,
              actualValue: emEarn.value,
              formattedExpected: fmtCurrency(bestExp, sheetCurrency),
              formattedActual: fmtCurrency(emEarn.value, sheetCurrency),
              detail: ok
                ? `Equity in Earnings (${fmtCurrency(emEarn.value, sheetCurrency)}) ties to Affiliate Net Income (${fmtCurrency(affNi.value, sheetCurrency)}) × Ownership (${fmtPct(emPctNorm)})${emEarnAlreadyNetOfAmort ? " net of Basis Amortization" : ""}.`
                : `Expected Equity in Earnings ${fmtCurrency(bestExp, sheetCurrency)}, but schedule reports ${fmtCurrency(emEarn.value, sheetCurrency)} (variance ${fmtCurrency(bestDiff, sheetCurrency)}).`,
              refs: [affNi.ref, emPctCell.ref, emEarn.ref, ...(emAmort ? [emAmort.ref] : [])],
            });
          }
        }
      }

      const begEm = m.get("BEG_EM");
      const emContrib = m.get("EM_CONTRIBUTIONS");
      const emOci = m.get("EM_SHARE_OCI");
      const emDiv = m.get("EM_DIVIDENDS_RECEIVED");
      const emImp = m.get("EM_IMPAIRMENT_DISPOSALS");
      const emFx = m.get("EM_FX_OTHER");
      const endEm = m.get("END_EM");
      if (
        !hasErr(
          "BEG_EM",
          "EM_CONTRIBUTIONS",
          "EM_SHARE_EARNINGS",
          "EM_SHARE_OCI",
          "EM_DIVIDENDS_RECEIVED",
          "EM_BASIS_AMORT",
          "EM_IMPAIRMENT_DISPOSALS",
          "EM_FX_OTHER",
          "END_EM",
        )
      ) {
        if (begEm && endEm && (emContrib || emEarn || emOci || emDiv || emAmort || emImp || emFx)) {
          // RT37-01: Do NOT double-subtract `emAmort` when `emEarn` was already proven net of `emAmort` (or when Affiliate NI is omitted and net presentation ties)!
          const expWithAmort =
            begEm.value +
            (emContrib?.value ?? 0) +
            (emEarn?.value ?? 0) +
            (emOci?.value ?? 0) +
            outflowImpact(emDiv) +
            outflowImpact(emAmort) +
            outflowImpact(emImp) +
            (emFx?.value ?? 0);
          const expWithoutAmort = expWithAmort - outflowImpact(emAmort);
          const useNetRollforward =
            emEarnAlreadyNetOfAmort ||
            (!affNi && Boolean(emEarn && emAmort) && Math.abs(endEm.value - expWithoutAmort) <= moneyTol && Math.abs(endEm.value - expWithAmort) > moneyTol);
          const expEndEm = useNetRollforward ? expWithoutAmort : expWithAmort;
          const diff = Math.abs(endEm.value - expEndEm);
          const ok = diff <= moneyTol;
          const refs = [begEm, emContrib, emEarn, emOci, emDiv, ...(useNetRollforward ? [] : [emAmort]), emImp, emFx, endEm]
            .filter((x): x is ExtractedConsolCell => Boolean(x))
            .map((x) => x.ref);
          pushCheck({
            kind: "CONSOL_EQUITY_METHOD_PROOF",
            sheet: sheet.name,
            period,
            title: ok
              ? `ASC 323 Equity-Method Investment Carrying Value Rollforward (${period})`
              : `ASC 323 Equity-Method Rollforward Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expEndEm,
            actualValue: endEm.value,
            formattedExpected: fmtCurrency(expEndEm, sheetCurrency),
            formattedActual: fmtCurrency(endEm.value, sheetCurrency),
            detail: ok
              ? `Beg Equity-Method Investment (${fmtCurrency(begEm.value, sheetCurrency)}) + Activity${useNetRollforward ? " (Equity in Earnings already net of Basis Amortization)" : ""} ties to Ending Carrying Value (${fmtCurrency(endEm.value, sheetCurrency)}).`
              : `Expected Ending Equity-Method Investment ${fmtCurrency(expEndEm, sheetCurrency)}, but schedule reports ${fmtCurrency(endEm.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
            refs,
          });
        }
        if (endEm && endEm.value < -moneyTol) {
          pushCheck({
            kind: "CONSOL_EQUITY_METHOD_PROOF",
            sheet: sheet.name,
            period,
            title: `ASC 323-10-35-20 Negative Equity-Method Carrying Value (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: endEm.value,
            formattedExpected: ">= $0.00",
            formattedActual: fmtCurrency(endEm.value, sheetCurrency),
            detail: `Ending Equity-Method carrying value (${fmtCurrency(endEm.value, sheetCurrency)}) is negative; under ASC 323-10-35-20 stop recognizing losses at zero unless legally committed to fund the investee.`,
            refs: [endEm.ref],
          });
        }
      }
    }

    // Chronological Multi-Period Carryforward Proofs (NCI & Equity-Method)
    const byGran = new Map<string, typeof timeline>();
    for (const t of timeline) {
      const arr = byGran.get(t.parsed.granularity) ?? [];
      arr.push(t);
      byGran.set(t.parsed.granularity, arr);
    }
    for (const arr of byGran.values()) {
      arr.sort((a, b) => a.parsed.seq - b.parsed.seq);
      for (let i = 0; i < arr.length - 1; i++) {
        const prev = arr[i]!;
        const next = arr[i + 1]!;
        if (next.parsed.seq !== prev.parsed.seq + 1) continue;

        if (prev.endNci && next.begNci) {
          const diff = Math.abs(next.begNci.value - prev.endNci.value);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CONSOL_NCI_ROLLFORWARD_PROOF",
            sheet: sheet.name,
            period: next.period,
            title: ok
              ? `NCI Opening Carryforward (${prev.period} -> ${next.period})`
              : `NCI Opening Carryforward Break (${prev.period} -> ${next.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.endNci.value,
            actualValue: next.begNci.value,
            formattedExpected: fmtCurrency(prev.endNci.value, sheetCurrency),
            formattedActual: fmtCurrency(next.begNci.value, sheetCurrency),
            detail: ok
              ? `Ending NCI (${prev.period}: ${fmtCurrency(prev.endNci.value, sheetCurrency)}) carries cleanly into Beginning NCI (${next.period}).`
              : `Prior Ending NCI (${prev.period}: ${fmtCurrency(prev.endNci.value, sheetCurrency)}) does not match Beginning NCI (${next.period}: ${fmtCurrency(next.begNci.value, sheetCurrency)}).`,
            refs: [prev.endNci.ref, next.begNci.ref],
          });
        }
        if (prev.endEm && next.begEm) {
          const diff = Math.abs(next.begEm.value - prev.endEm.value);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "CONSOL_EQUITY_METHOD_PROOF",
            sheet: sheet.name,
            period: next.period,
            title: ok
              ? `Equity-Method Opening Carryforward (${prev.period} -> ${next.period})`
              : `Equity-Method Opening Carryforward Break (${prev.period} -> ${next.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.endEm.value,
            actualValue: next.begEm.value,
            formattedExpected: fmtCurrency(prev.endEm.value, sheetCurrency),
            formattedActual: fmtCurrency(next.begEm.value, sheetCurrency),
            detail: ok
              ? `Ending Equity-Method Investment (${prev.period}: ${fmtCurrency(prev.endEm.value, sheetCurrency)}) carries cleanly into Beginning Balance (${next.period}).`
              : `Prior Ending Equity-Method (${prev.period}: ${fmtCurrency(prev.endEm.value, sheetCurrency)}) does not match Beginning Balance (${next.period}: ${fmtCurrency(next.begEm.value, sheetCurrency)}).`,
            refs: [prev.endEm.ref, next.begEm.ref],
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
      `Multiple currencies detected across consolidation schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: ConsolidationAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT37-12: Select chronologically latest snapshot (handles reverse-chronological columns like FY 2025, FY 2024!)
  const sortedByTime = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    if (pa && !pb) return 1;
    if (!pa && pb) return -1;
    return a.periodIndex - b.periodIndex;
  });
  const latest = sortedByTime[sortedByTime.length - 1];
  const latestEndNci = [...sortedByTime].reverse().find((s) => s.endNci !== undefined)?.endNci;
  const latestEndEquityMethod = [...sortedByTime].reverse().find((s) => s.endEquityMethod !== undefined)?.endEquityMethod;
  const latestConsolNi = [...sortedByTime].reverse().find((s) => s.consolidatedNetIncome !== undefined)?.consolidatedNetIncome;
  const latestUnrIc = [...sortedByTime].reverse().find((s) => s.unrealizedIcProfit !== undefined)?.unrealizedIcProfit;

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      hasConsolidatingWorksheet,
      entityColumnCount: maxEntityColCount,
      rollupLineCount: rollupLines.length,
      periodCount: schedule.length,
      latestConsolidatedNetIncome: latestConsolNi ?? latest?.consolidatedNetIncome,
      latestEndNci,
      latestEndEquityMethod,
      latestUnrealizedIcProfit: latestUnrIc,
    },
    rollupLines,
    schedule,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

function mdCell(s: string): string {
  return s.replace(/[\r\n\t]+/g, " ").replace(/\|/g, "\\|").trim();
}

export function buildConsolidationAuditMemoMarkdown(
  report: ConsolidationAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  // RT37-18: Sanitize all interpolated header & table fields via `mdCell()` to prevent Markdown line/table injection!
  const lines: string[] = [
    "# Crossfoot ASC 810 / ASC 323 & IFRS 10 Consolidation, NCI & Equity-Method Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${mdCell(report.metrics.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)}`,
    `- **Consolidating Roll-Up Lines:** ${report.rollupLines.length} · **Schedule Periods:** ${report.schedule.length}`,
  ];
  if (report.metrics.latestEndNci !== undefined) {
    lines.push(`- **Latest Ending NCI:** ${fmtCurrency(report.metrics.latestEndNci, ccy)}`);
  }
  if (report.metrics.latestEndEquityMethod !== undefined) {
    lines.push(`- **Latest Ending Equity-Method Investments:** ${fmtCurrency(report.metrics.latestEndEquityMethod, ccy)}`);
  }
  if (report.metrics.latestUnrealizedIcProfit !== undefined) {
    lines.push(`- **Latest Unrealized IC Profit Elimination:** ${fmtCurrency(report.metrics.latestUnrealizedIcProfit, ccy)}`);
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
  lines.push("", `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload browser & CLI financial verification)._`);
  return lines.join("\n");
}
