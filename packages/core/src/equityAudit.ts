/**
 * Crossfoot v4.9.0 — Institutional ASC 505 / IAS 1 Statement of Stockholders' Equity,
 * Retained Earnings Rollforward, Treasury Stock, AOCI & Common Share Count Reconciliation Audit Engine!
 *
 * Audits BOTH:
 *  - Path A (Matrix Statement of Stockholders' Equity):
 *    Columns = Equity Accounts (Common Stock / Par Value, APIC, Retained Earnings / Accumulated Deficit,
 *    AOCI, Treasury Stock, Non-Controlling Interest (NCI), Total Stockholders' Equity).
 *    Rows = Beginning Balance -> Activity Lines (Net Income, OCI, SBC, Issuances, Repurchases, Dividends, etc.) -> Ending Balance.
 *    1. Horizontal Cross-Foot Proof (`EQ_HORIZONTAL_PROOF`): Sum(Component Columns) === Total Equity on EVERY row!
 *    2. Vertical Column Rollforward Proof (`EQ_VERTICAL_ROLLFORWARD_PROOF`): Beginning Balance + Sum(Activity Rows) === Ending Balance on EVERY column!
 *  - Path B (Multi-Period Retained Earnings, Treasury Stock, AOCI & Share Count Schedule):
 *    3. Retained Earnings Rollforward (`Beg RE + Net Income - Dividends +/- Adjustments === End RE`) + AOCI Rollforward (`Beg AOCI + Net OCI === End AOCI`)
 *       + Treasury Stock Rollforward (`Beg Treasury - Repurchases + Reissuances/Retirements === End Treasury`)
 *    4. Common Share Count & Par Value Proofs (`EQ_SHARE_COUNT_PROOF`):
 *       - Shares Issued - |Treasury Shares| === Shares Outstanding (plus `|Treasury Shares| <= Shares Issued` & non-negative guards!)
 *       - Beg Shares Outstanding + Shares Issued/Vested - Shares Repurchased === End Shares Outstanding
 *       - Common Stock ($) === Shares Issued * Par Value per Share (when Par Value per Share is present!)
 *    5. Dividends, Buyback Price & Capital Deficiency Checks (`EQ_DIVIDEND_BUYBACK_PROOF`):
 *       - |Share Repurchases ($)| === Shares Repurchased * Avg Repurchase Price
 *       - Capital Deficiency Watch (WARNING when Ending Total Stockholders' Equity < 0!)
 *    6. Formula Evaluation Error Audit (`EQ_EVAL_ERROR`) on any equity matrix or share rollforward cell.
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

export type EquityCheckKind =
  | "EQ_HORIZONTAL_PROOF"
  | "EQ_VERTICAL_ROLLFORWARD_PROOF"
  | "EQ_SHARE_COUNT_PROOF"
  | "EQ_DIVIDEND_BUYBACK_PROOF"
  | "EQ_EVAL_ERROR";

export interface EquityCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface EquityAuditCheck {
  id: string;
  kind: EquityCheckKind;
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
  refs: EquityCellRef[];
}

export interface EquityMatrixRowSummary {
  sheet: string;
  currency: string;
  activityLabel: string;
  expectedTotal: number;
  reportedTotal: number;
  variance: number;
  status: "PASS" | "FAIL";
  refs: EquityCellRef[];
}

export interface EquityPeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // Retained Earnings
  begRetainedEarnings?: number;
  netIncome?: number;
  dividendsDeclared?: number;
  reOtherAdj?: number;
  endRetainedEarnings?: number;
  // AOCI
  begAoci?: number;
  netOci?: number;
  endAoci?: number;
  // Treasury Stock ($)
  begTreasuryStock?: number;
  shareRepurchasesDollars?: number;
  treasuryReissuancesDollars?: number;
  endTreasuryStock?: number;
  // Total Equity & Common Stock
  commonStockDollars?: number;
  apicDollars?: number;
  endTotalEquity?: number;
  // Share Counts & Per-Share
  parValuePerShare?: number;
  sharesIssued?: number;
  treasuryShares?: number;
  begSharesOutstanding?: number;
  sharesIssuedInPeriod?: number;
  sharesRepurchasedInPeriod?: number;
  endSharesOutstanding?: number;
  avgRepurchasePrice?: number;
  refs: EquityCellRef[];
}

export interface EquityAuditMetrics {
  standardLabel: string;
  hasEquityMatrix: boolean;
  matrixColumnCount: number;
  matrixRowCount: number;
  periodCount: number;
  latestEndTotalEquity?: number;
  latestEndTotalEquityCurrency?: string;
  latestEndRetainedEarnings?: number;
  latestEndRetainedEarningsCurrency?: string;
  latestEndTreasuryStock?: number;
  latestEndTreasuryStockCurrency?: string;
  latestEndSharesOutstanding?: number;
}

export interface EquityAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: EquityAuditMetrics;
  matrixRows: EquityMatrixRowSummary[];
  schedule: EquityPeriodSnapshot[];
  checks: EquityAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface EquityAuditOptions {
  materiality?: number;
}

type EqSeriesKey =
  | "BEG_RE"
  | "NET_INCOME"
  | "DIVIDENDS_DECLARED"
  | "RE_OTHER_ADJ"
  | "END_RE"
  | "BEG_AOCI"
  | "NET_OCI"
  | "END_AOCI"
  | "BEG_TREASURY"
  | "SHARE_REPURCHASES_DOLLARS"
  | "TREASURY_REISSUANCES_DOLLARS"
  | "END_TREASURY"
  | "COMMON_STOCK_DOLLARS"
  | "APIC_DOLLARS"
  | "END_TOTAL_EQUITY"
  | "PAR_VALUE_PER_SHARE"
  | "SHARES_ISSUED"
  | "TREASURY_SHARES"
  | "BEG_SHARES_OUTSTANDING"
  | "SHARES_ISSUED_IN_PERIOD"
  | "SHARES_REPURCHASED_IN_PERIOD"
  | "END_SHARES_OUTSTANDING"
  | "AVG_REPURCHASE_PRICE";

const SHARE_COUNT_KEYS = new Set<EqSeriesKey>([
  "SHARES_ISSUED",
  "TREASURY_SHARES",
  "BEG_SHARES_OUTSTANDING",
  "SHARES_ISSUED_IN_PERIOD",
  "SHARES_REPURCHASED_IN_PERIOD",
  "END_SHARES_OUTSTANDING",
]);

const PER_SHARE_KEYS = new Set<EqSeriesKey>(["PAR_VALUE_PER_SHARE", "AVG_REPURCHASE_PRICE"]);

const ADDITIVE_EQ_KEYS = new Set<EqSeriesKey>([
  "RE_OTHER_ADJ",
  "DIVIDENDS_DECLARED",
  "NET_OCI",
  "SHARE_REPURCHASES_DOLLARS",
  "SHARES_ISSUED_IN_PERIOD",
  "SHARES_REPURCHASED_IN_PERIOD",
]);

interface ExtractedEqCell {
  value: number;
  rawNumber: number;
  scale: number;
  label: string;
  ref: EquityCellRef;
  extraRefs?: EquityCellRef[];
}

function allRefs(c?: ExtractedEqCell): EquityCellRef[] {
  if (!c) return [];
  return [c.ref, ...(c.extraRefs ?? [])];
}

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

function fmtShares(val: number): string {
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B sh`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M sh`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(2)}K sh`;
  return `${sign}${abs.toFixed(0)} sh`;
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

/**
 * RT39-06: Dedicated share-count scale parser so banners like "($ in millions, shares in thousands)"
 * or row labels like "(shares in thousands)" / "(in 000s)" never inherit monetary 1e6 scale!
 */
function detectShareUnitScaleFromText(text: string, isBanner = false): number | null {
  const lower = text.toLowerCase();
  // Explicit "shares in X" phrase (works inside banners AND row labels!)
  if (/\bshares?\s+(?:in\s+)?(?:billions?|bn)\b/i.test(lower)) return 1_000_000_000;
  if (/\bshares?\s+(?:in\s+)?(?:millions?|mn)\b/i.test(lower)) return 1_000_000;
  if (/\bshares?\s+(?:in\s+)?(?:thousands?|000s?|'000|1000s?)\b/i.test(lower)) return 1_000;
  if (/\b(?:exact\s+shares?|whole\s+shares?|shares?\s+in\s+ones|except\s+share)\b/i.test(lower)) return 1;
  if (isBanner) return null; // Banner without explicit share scale falls back to monetary scale unless row specifies
  // Row-level parenthetical unit markers like "(M)", "(in thousands)", "(in 000s)", "('000)", "(K)", "(B)"
  if (/\(\s*(?:shares?\s+in\s+)?(?:b|bn|billions?)\s*\)|\bin\s+billions?\b/i.test(lower)) return 1_000_000_000;
  if (/\(\s*(?:shares?\s+in\s+)?(?:m|mn|millions?)\s*\)|\bin\s+millions?\b/i.test(lower)) return 1_000_000;
  if (/\(\s*(?:shares?\s+in\s+|in\s+)?(?:k|000s?|'000|1000s?|thousands?)\s*\)|\bin\s+(?:thousands?|000s?|'000|1000s?)\b/i.test(lower)) {
    return 1_000;
  }
  return null;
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

function outflowImpact(cell?: ExtractedEqCell): number {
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

interface EquityMatrixLayout {
  headerRow: number;
  labelCol: number;
  componentCols: Array<{
    col: number;
    label: string;
    isSharesCol: boolean;
    isContraCol: boolean;
    isNciCol: boolean;
    colScale: number | null;
  }>;
  parentSubtotalCol?: { col: number; label: string };
  totalCol: number;
  totalLabel: string;
}

function detectEquityMatrixLayout(
  grid: Map<string, XlsxCellModel>,
  maxRow: number,
  maxCol: number,
  labelCol: number,
  isEquityBanner: boolean,
): EquityMatrixLayout | null {
  const isSubHeaderToken = (s: string): boolean =>
    /^(?:shares?|amount|\$|usd|eur|gbp|dollars?|par\s+value|value|balance|common\s+shares?|treasury\s+shares?)(?:\s*\([^)]*\))?$/i.test(
      s.trim(),
    );

  for (let r = 1; r <= Math.min(maxRow, 12); r++) {
    // RT39-04: Detect 2-row stacked / merged headers (e.g. Row r = "Common Stock", Row r+1 = "Shares" | "Amount")
    let subHeaderHits = 0;
    let rNextHasNumbers = false;
    if (r + 1 <= maxRow) {
      for (let c = labelCol + 1; c <= Math.min(maxCol, 30); c++) {
        const sub = grid.get(`${r + 1}:${c}`);
        if (!sub) continue;
        if (getNumericFromCell(sub) !== null) {
          rNextHasNumbers = true;
          break;
        }
        const st = getStringFromCell(sub);
        if (st && isSubHeaderToken(st)) subHeaderHits += 1;
      }
    }
    const useTwoRowHeader = !rNextHasNumbers && subHeaderHits >= 2;

    const componentCols: EquityMatrixLayout["componentCols"] = [];
    const totalCandidates: Array<{ col: number; label: string; isParentOnly: boolean; isStandaloneTotal: boolean }> = [];
    let lastParentGroup = "";

    for (let c = labelCol + 1; c <= Math.min(maxCol, 30); c++) {
      const topCell = grid.get(`${r}:${c}`);
      const topStr = topCell ? getStringFromCell(topCell) : "";
      const subCell = useTwoRowHeader ? grid.get(`${r + 1}:${c}`) : undefined;
      const subStr = subCell ? getStringFromCell(subCell) : "";

      if (topStr) lastParentGroup = topStr;
      let s = topStr;
      if (useTwoRowHeader) {
        if (topStr && subStr) {
          s = `${topStr} - ${subStr}`;
        } else if (!topStr && subStr && lastParentGroup) {
          // Inherit merged parent header (e.g. "Common Stock" spanning Shares & Amount!)
          s = `${lastParentGroup} - ${subStr}`;
        } else if (!topStr && subStr) {
          s = subStr;
        }
      }
      if (!s) continue;
      const low = s.toLowerCase();

      const isExplicitTotal =
        /\b(?:total\s+(?:stockholders'?\s+|shareholders'?\s+|consolidated\s+)?equity|total\s+equity\s+attributable)\b/i.test(low) &&
        !/\bprior\b/i.test(low);
      const isStandaloneTotal = /^total(?:\s+equity|\s*\(?\$?\)?)?$/i.test(low.trim());

      if (isExplicitTotal || (isStandaloneTotal && isEquityBanner)) {
        const isParentOnly =
          /\battributable\s+to\s+(?:parent|company|common|stockholders|shareholders)\b/i.test(low) ||
          (/\b(?:stockholders'?\s+|shareholders'?\s+)equity\b/i.test(low) && !/\bconsolidated\b/i.test(low));
        totalCandidates.push({ col: c, label: s, isParentOnly, isStandaloneTotal });
        continue;
      }

      // RT39-04: Do NOT exclude `par value` from `isSharesCol` when `shares` is explicitly present without dollar/amount markers!
      const isSharesCol =
        /\b(?:shares?|common\s+shares)\b/i.test(low) &&
        !/\b(?:dollars?|amount|cost|stock\s*\(\$)\b/i.test(low) &&
        !(/(?:\$|usd|eur|gbp)/i.test(low) && !/\bpar\s+value\b/i.test(low));
      const isNciCol = /\b(?:non[\s-]*controlling|\bnci\b|minority\s+interest)\b/i.test(low);
      const isEquityAcct =
        /\b(?:common\s+stock|preferred\s+stock|share\s+capital|paid[\s-]*in\s+capital|\bapic\b|share\s+premium|retained\s+earnings|accumulated\s+deficit|accumulated\s+other\s+comprehensive|\baoci\b|other\s+reserves?|treasury\s+stock|treasury\s+shares|non[\s-]*controlling|\bnci\b|minority\s+interest)\b/i.test(
          low,
        );
      if (isEquityAcct) {
        const colScale = isSharesCol
          ? detectShareUnitScaleFromText(s, false)
          : (() => {
              const sc = detectUnitScaleFromText(s);
              return sc !== 1 ? sc : null;
            })();
        componentCols.push({
          col: c,
          label: s,
          isSharesCol,
          isContraCol: /\btreasury\b/i.test(low) && !isSharesCol,
          isNciCol,
          colScale,
        });
      }
    }

    const monetaryComponents = componentCols.filter((cc) => !cc.isSharesCol);
    // RT39-02: When BOTH an intermediate Parent Total Equity column AND a rightmost Consolidated Total Equity column exist (with NCI between them),
    // pick the rightmost Total column as `totalCol` and record the intermediate column as `parentSubtotalCol`!
    if (totalCandidates.length > 0 && monetaryComponents.length >= 2) {
      const rightmostTotal = totalCandidates[totalCandidates.length - 1]!;
      let parentSubtotalCol: EquityMatrixLayout["parentSubtotalCol"];
      if (totalCandidates.length >= 2) {
        const earlier = totalCandidates[0]!;
        const hasNciAfterEarlier = componentCols.some((cc) => cc.isNciCol && cc.col > earlier.col && cc.col < rightmostTotal.col);
        if (hasNciAfterEarlier || earlier.isParentOnly) {
          parentSubtotalCol = { col: earlier.col, label: earlier.label };
        }
      }
      return {
        headerRow: useTwoRowHeader ? r + 1 : r,
        labelCol,
        componentCols,
        parentSubtotalCol,
        totalCol: rightmostTotal.col,
        totalLabel: rightmostTotal.label,
      };
    }
  }
  return null;
}

type EqSectionHint = "DEFAULT" | "RETAINED_EARNINGS" | "AOCI" | "TREASURY" | "SHARES";

function detectEqSectionHint(label: string): EqSectionHint | null {
  const l = label.toLowerCase();
  if (/\b(?:retained\s+earnings|accumulated\s+deficit)\b/i.test(l)) return "RETAINED_EARNINGS";
  if (/\b(?:accumulated\s+other\s+comprehensive|\baoci\b)\b/i.test(l)) return "AOCI";
  if (/\b(?:treasury\s+stock|share\s+repurchases?)\b/i.test(l)) return "TREASURY";
  if (/\b(?:common\s+shares?|share\s+count|shares?\s+outstanding|share\s+reconciliation)\b/i.test(l)) return "SHARES";
  return null;
}

function classifyEqLabel(label: string, section: EqSectionHint): EqSeriesKey | null {
  const l = label.toLowerCase().trim();
  if (!l || /%|\b(?:ratio|payout\s+ratio|yield|margin|pct|percent)\b/i.test(l)) return null;

  // RT39-05: Per-share pricing & par value (NEVER hijack "Common stock ($0.10 par value)" dollar rows!)
  if (
    !/^(?:common|preferred)\s+stock\b/i.test(l) &&
    (/\bpar\s+value\s+per\s+share\b|\bper\s+share\s+par\s+value\b|^par\s+value(?:\s*\(?\$?\)?)?$/i.test(l))
  ) {
    return "PAR_VALUE_PER_SHARE";
  }
  if (/\b(?:average|avg\.?)\s+(?:repurchase|buyback)\s+price\b/i.test(l)) return "AVG_REPURCHASE_PRICE";

  // ── PASS 1 (RT39-01): Explicit account labels ALWAYS win over section hints! ──
  // Explicit Share Count labels
  const isShareLabel =
    /\bshares?\b/i.test(l) &&
    !/\b(?:dollars?|\$|value|amount|cost|stock[\s-]*based|share[\s-]*based|repurchases?\s*\(\$|repurchases?\s+cost)\b/i.test(l);
  if (isShareLabel) {
    if (/\b(?:beginning|opening)\s+(?:common\s+)?shares?\s+outstanding\b/i.test(l)) return "BEG_SHARES_OUTSTANDING";
    if (/\b(?:ending|closing)\s+(?:common\s+)?shares?\s+outstanding\b/i.test(l)) return "END_SHARES_OUTSTANDING";
    if (/^(?:common\s+)?shares?\s+outstanding(?:\s*\([^)]*\))?$/i.test(l)) return "END_SHARES_OUTSTANDING";
    if (/\b(?:treasury\s+shares?|shares?\s+held\s+in\s+treasury)\b/i.test(l)) return "TREASURY_SHARES";
    if (/\b(?:shares?\s+repurchased|repurchased\s+shares?|buyback\s+shares?)\b/i.test(l)) return "SHARES_REPURCHASED_IN_PERIOD";
    if (
      /\b(?:new\s+shares?\s+issued|shares?\s+issued\s+(?:in\s+period|for|under|upon)|option\s+exercises?\s*\(?shares?\)?|rsu\s+vesting\s*\(?shares?\)?)\b/i.test(
        l,
      )
    ) {
      return "SHARES_ISSUED_IN_PERIOD";
    }
    if (/\b(?:common\s+)?shares?\s+issued\b/i.test(l)) return "SHARES_ISSUED";
  }

  // Explicit Retained Earnings labels
  if (/\b(?:beginning|opening)\s+(?:retained\s+earnings|accumulated\s+deficit)\b/i.test(l)) return "BEG_RE";
  if (/\b(?:ending|closing)\s+(?:retained\s+earnings|accumulated\s+deficit)\b/i.test(l)) return "END_RE";
  if (/^(?:consolidated\s+)?net\s+(?:income|earnings|loss)\b/i.test(l)) return "NET_INCOME";
  // RT39-10: Exclude Dividends Receivable / Payable / Income / Yield / Per Share!
  if (
    /\b(?:cash\s+|common\s+|preferred\s+)?dividends?\s*(?:declared|paid)?\b/i.test(l) &&
    !/\b(?:per\s+share|receivable|payable|income|yield)\b/i.test(l)
  ) {
    return "DIVIDENDS_DECLARED";
  }

  // Explicit AOCI labels
  if (/\b(?:beginning|opening)\s+(?:aoci|accumulated\s+other\s+comprehensive)\b/i.test(l)) return "BEG_AOCI";
  if (/\b(?:ending|closing)\s+(?:aoci|accumulated\s+other\s+comprehensive)\b/i.test(l)) return "END_AOCI";
  if (/\b(?:other\s+comprehensive\s+(?:income|loss)|net\s+oci|\boci\b)\b/i.test(l) && !/\baccumulated\b/i.test(l)) {
    return "NET_OCI";
  }

  // Explicit Treasury Stock ($) labels
  if (/\b(?:beginning|opening)\s+treasury\s+stock\b/i.test(l)) return "BEG_TREASURY";
  if (/\b(?:ending|closing)\s+treasury\s+stock\b/i.test(l)) return "END_TREASURY";
  if (
    /\b(?:share\s+repurchases?|stock\s+repurchases?|treasury\s+stock\s+purchased|buybacks?|accelerated\s+share\s+repurchases?|open[\s-]*market\s+repurchases?)\b/i.test(
      l,
    ) &&
    !/\bprice\b/i.test(l)
  ) {
    return "SHARE_REPURCHASES_DOLLARS";
  }
  if (/\b(?:treasury\s+(?:stock\s+)?(?:reissuances?|retirements?|reissued)|reissuance\s+of\s+treasury)\b/i.test(l)) {
    return "TREASURY_REISSUANCES_DOLLARS";
  }

  // Explicit Common Stock ($), APIC & Total Equity (RT39-05 + RT39-10: allow par-value parentheticals & "Ending Total Equity"!)
  if (/^common\s+stock(?:\s*,?\s*(?:\$?[\d.]+\s+par\s+value|at\s+par|\([^)]*\)))*$/i.test(l)) return "COMMON_STOCK_DOLLARS";
  if (/\b(?:additional\s+paid[\s-]*in\s+capital|\bapic\b|share\s+premium)\b/i.test(l)) return "APIC_DOLLARS";
  if (
    /\b(?:ending|closing)\s+(?:total\s+)?(?:stockholders'?\s+|shareholders'?\s+)?equity\b|\btotal\s+(?:stockholders'?\s+|shareholders'?\s+)?equity\b/i.test(
      l,
    )
  ) {
    return "END_TOTAL_EQUITY";
  }

  // ── PASS 2 (RT39-01): Generic section-contextual fallbacks ONLY when no explicit account name matched! ──
  if (section === "SHARES") {
    if (/\b(?:beginning|opening)\b/i.test(l)) return "BEG_SHARES_OUTSTANDING";
    if (/\b(?:ending|closing)\b/i.test(l)) return "END_SHARES_OUTSTANDING";
  } else if (section === "RETAINED_EARNINGS") {
    if (/\b(?:beginning|opening)\b/i.test(l)) return "BEG_RE";
    if (/\b(?:ending|closing)\b/i.test(l)) return "END_RE";
    if (
      /\b(?:adoption|cumulative\s+effect|retirement|other|adjustments?)\b/i.test(l) &&
      !/\b(?:comprehensive|\boci\b|treasury|shares?)\b/i.test(l)
    ) {
      return "RE_OTHER_ADJ";
    }
  } else if (section === "AOCI") {
    if (/\b(?:beginning|opening)\b/i.test(l)) return "BEG_AOCI";
    if (/\b(?:ending|closing)\b/i.test(l)) return "END_AOCI";
  } else if (section === "TREASURY") {
    if (/\b(?:beginning|opening)\b/i.test(l)) return "BEG_TREASURY";
    if (/\b(?:ending|closing)\b/i.test(l)) return "END_TREASURY";
  }

  return null;
}

export function runEquityAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: EquityAuditOptions = {},
): EquityAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): EquityAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 505 / IAS 1",
      hasEquityMatrix: false,
      matrixColumnCount: 0,
      matrixRowCount: 0,
      periodCount: 0,
    },
    matrixRows: [],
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

  const checks: EquityAuditCheck[] = [];
  const warnings: string[] = [];
  const matrixRows: EquityMatrixRowSummary[] = [];
  const schedule: EquityPeriodSnapshot[] = [];
  let checkSeq = 0;
  const pushCheck = (c: Omit<EquityAuditCheck, "id">) => {
    checkSeq += 1;
    checks.push({ id: `EQ-${checkSeq}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 505 / IAS 1";
  let anySheetMatched = false;
  let hasEquityMatrix = false;
  let maxMatrixColCount = 0;
  let latestMatrixEndTotalEquity: number | undefined;
  let latestMatrixEndTotalEquityCcy: string | undefined;
  let latestMatrixEndRe: number | undefined;
  let latestMatrixEndReCcy: string | undefined;
  let latestMatrixEndTreasury: number | undefined;
  let latestMatrixEndTreasuryCcy: string | undefined;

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
    const bannerShareScale = detectShareUnitScaleFromText(bannerText, true);
    const shareSheetScale = bannerShareScale !== null ? bannerShareScale : sheetScale;
    const mentionsIas1 = /\bias\s*1\b|\bifrs\b/i.test(bannerText);
    const mentionsAsc505 = /\basc\s*505\b/i.test(bannerText);
    const sheetStd = mentionsIas1 && !mentionsAsc505 ? "IAS 1" : mentionsAsc505 && !mentionsIas1 ? "ASC 505" : "ASC 505 / IAS 1";
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);

    const isEquityBanner =
      /\b(?:statement\s+of\s+(?:changes\s+in\s+|consolidated\s+)?(?:stockholders'?\s+|shareholders'?\s+)?equity|stockholders'?\s+equity|shareholders'?\s+equity|changes\s+in\s+equity|asc\s*505|ias\s*1)\b/i.test(
        bannerText,
      );
    const isBalanceSheetBanner = /\b(?:balance\s+sheet|statement\s+of\s+financial\s+position)\b/i.test(bannerText) && !/\b(?:statement\s+of\s+(?:changes\s+in\s+)?(?:stockholders'?\s+|shareholders'?\s+)?equity|retained\s+earnings\s+rollforward|asc\s*505)\b/i.test(bannerText);

    const labelCol = detectLabelColumn(grid, maxRow);

    // ── PATH A: Matrix Statement of Stockholders' Equity (Horizontal Cross-Foot + Vertical Column Rollforwards) ──
    const layout = detectEquityMatrixLayout(grid, maxRow, maxCol, labelCol, isEquityBanner);
    const pathAConsumedRows = new Set<number>();
    if (layout) {
      hasEquityMatrix = true;
      anySheetMatched = true;
      if (primaryCurrency === null) primaryCurrency = sheetCurrency;
      seenCurrencies.add(sheetCurrency);
      if (primaryStandard === "ASC 505 / IAS 1" && sheetStd !== "ASC 505 / IAS 1") {
        primaryStandard = sheetStd;
      }

      const monetaryCols = layout.componentCols.filter((c) => !c.isSharesCol);
      const parentCols = layout.parentSubtotalCol
        ? monetaryCols.filter((c) => !c.isNciCol && c.col < layout.parentSubtotalCol!.col)
        : [];
      const nciCols = monetaryCols.filter((c) => c.isNciCol);
      if (monetaryCols.length + 1 + (layout.parentSubtotalCol ? 1 : 0) > maxMatrixColCount) {
        maxMatrixColCount = monetaryCols.length + 1 + (layout.parentSubtotalCol ? 1 : 0);
      }

      // RT39-04: Detect whether Treasury Stock contra column is presented as positive cost magnitude (consistent subtraction!)
      const contraCols = monetaryCols.filter((c) => c.isContraCol);
      let positiveContraMode = false;
      if (contraCols.length > 0) {
        let posMatchHits = 0;
        let signedMatchHits = 0;
        for (let r = layout.headerRow + 1; r <= Math.min(maxRow, 300); r++) {
          const totCell = grid.get(`${r}:${layout.totalCol}`);
          const totRaw = totCell ? getNumericFromCell(totCell) : null;
          if (totRaw === null) continue;
          let sumSigned = 0;
          let sumNegContra = 0;
          let hasPosContra = false;
          for (const cc of monetaryCols) {
            const c = grid.get(`${r}:${cc.col}`);
            const n = c ? getNumericFromCell(c) : null;
            if (n === null) continue;
            const sc = cc.colScale ?? sheetScale;
            const v = n * sc;
            sumSigned += v;
            if (cc.isContraCol) {
              sumNegContra -= v;
              if (v > moneyTol) hasPosContra = true;
            } else {
              sumNegContra += v;
            }
          }
          if (hasPosContra) {
            const totVal = totRaw * sheetScale;
            if (Math.abs(totVal - sumNegContra) <= moneyTol) posMatchHits += 1;
            if (Math.abs(totVal - sumSigned) <= moneyTol) signedMatchHits += 1;
          }
        }
        if (posMatchHits > 0 && signedMatchHits === 0) {
          positiveContraMode = true;
        }
      }

      // Track vertical blocks (Beginning Balance -> Activity Rows -> Ending Balance; supports multi-year stacked equity statements!)
      type ColRollBlock = {
        begLabel: string;
        begRow: number;
        begVals: Map<number, { val: number; ref: EquityCellRef }>;
        actSums: Map<number, { sum: number; count: number; refs: EquityCellRef[] }>;
        hasErrByCol: Set<number>;
      };
      let activeBlock: ColRollBlock | null = null;

      const allNumericCols: Array<{ col: number; label: string; isSharesCol: boolean; isContraCol: boolean; scale: number }> = [
        ...layout.componentCols.map((c) => ({
          col: c.col,
          label: c.label,
          isSharesCol: c.isSharesCol,
          isContraCol: c.isContraCol,
          scale: c.colScale ?? (c.isSharesCol ? shareSheetScale : sheetScale),
        })),
        ...(layout.parentSubtotalCol
          ? [{ col: layout.parentSubtotalCol.col, label: layout.parentSubtotalCol.label, isSharesCol: false, isContraCol: false, scale: sheetScale }]
          : []),
        { col: layout.totalCol, label: layout.totalLabel, isSharesCol: false, isContraCol: false, scale: sheetScale },
      ];

      for (let r = layout.headerRow + 1; r <= Math.min(maxRow, 300); r++) {
        const lblCell = grid.get(`${r}:${layout.labelCol}`);
        const label = lblCell ? getStringFromCell(lblCell) : "";
        if (!label) continue;

        const isAdjustedOpenRow =
          /\b(?:balance|beginning\s+balance|opening\s+balance)\b/i.test(label) &&
          /\b(?:as\s+adjusted|as\s+restated|adjusted\s+balance|after\s+adoption)\b/i.test(label);
        const isBegRow =
          !isAdjustedOpenRow &&
          /\b(?:balance\s+(?:at|as\s+of)\s+(?:beginning|january\s+1|jan\s+1)|beginning\s+balance|opening\s+balance)\b/i.test(label);
        const isEndRow = /\b(?:balance\s+(?:at|as\s+of)\s+(?:end|december\s+31|dec\s+31)|ending\s+balance|closing\s+balance)\b/i.test(label);
        const isGenericBalRow = !isAdjustedOpenRow && /^balance\s+(?:at|as\s+of)\b/i.test(label);
        const isSubtotalActivityRow =
          !isBegRow &&
          !isEndRow &&
          !isGenericBalRow &&
          !isAdjustedOpenRow &&
          /\b(?:total\s+comprehensive\s+(?:income|loss)|^comprehensive\s+(?:income|loss)$|subtotal|total\s+changes(?:\s+in\s+equity)?)\b/i.test(
            label.trim(),
          );

        let rowHasAnyVal = false;
        let rowHasEvalErr = false;
        let rowPeriodHeaderHits = 0;
        for (const colInfo of allNumericCols) {
          const cell = grid.get(`${r}:${colInfo.col}`);
          if (!cell) continue;
          const err = getCellErrorString(cell);
          if (err) {
            rowHasEvalErr = true;
            rowHasAnyVal = true;
            if (activeBlock) activeBlock.hasErrByCol.add(colInfo.col);
            pushCheck({
              kind: "EQ_EVAL_ERROR",
              accountKey: `COL_${colInfo.col}`,
              sheet: sheet.name,
              title: `Formula Error on Equity Matrix "${label}" (${colInfo.label})`,
              status: "FAIL",
              severity: "RED",
              formattedExpected: "Finite numeric value",
              formattedActual: err,
              detail: `Cell ${sheet.name}!${cell.address} ("${label}" / "${colInfo.label}") evaluated to Excel error ${err}.`,
              refs: [{ sheet: sheet.name, address: cell.address, label: `${label} (${colInfo.label})` }],
            });
          } else if (getNumericFromCell(cell) !== null) {
            rowHasAnyVal = true;
          } else {
            const st = getStringFromCell(cell);
            if (st && isLikelyPeriodHeader(st)) rowPeriodHeaderHits += 1;
          }
        }
        // RT39-11: Stop Path A when a supplementary multi-period table header (e.g. "FY 2024 | FY 2025") starts below the matrix!
        if (!rowHasAnyVal && rowPeriodHeaderHits >= 1 && pathAConsumedRows.size >= 2) {
          break;
        }
        if (!rowHasAnyVal) continue;
        pathAConsumedRows.add(r);

        // Horizontal Cross-Foot Proof: Sum(Monetary Component Columns) === Total Equity Column!
        if (!rowHasEvalErr) {
          const totCell = grid.get(`${r}:${layout.totalCol}`);
          const totRaw = totCell ? getNumericFromCell(totCell) : null;
          if (totCell && totRaw !== null) {
            const totVal = totRaw * sheetScale;
            let compSum = 0;
            let anyComp = false;
            const refs: EquityCellRef[] = [];
            for (const cc of monetaryCols) {
              const cell = grid.get(`${r}:${cc.col}`);
              if (!cell) continue;
              const num = getNumericFromCell(cell);
              if (num === null) continue;
              anyComp = true;
              const v = num * (cc.colScale ?? sheetScale);
              compSum += cc.isContraCol && positiveContraMode ? -v : v;
              refs.push({ sheet: sheet.name, address: cell.address, label: `${label} (${cc.label})` });
            }
            if (anyComp) {
              refs.push({ sheet: sheet.name, address: totCell.address, label: `${label} (${layout.totalLabel})` });
              const diff = Math.abs(totVal - compSum);
              const ok = diff <= moneyTol;
              matrixRows.push({
                sheet: sheet.name,
                currency: sheetCurrency,
                activityLabel: label,
                expectedTotal: compSum,
                reportedTotal: totVal,
                variance: totVal - compSum,
                status: ok ? "PASS" : "FAIL",
                refs,
              });
              pushCheck({
                kind: "EQ_HORIZONTAL_PROOF",
                accountKey: `MATRIX_ROW_${r}`,
                sheet: sheet.name,
                title: ok
                  ? `Equity Matrix Horizontal Cross-Foot: ${label}`
                  : `Equity Matrix Horizontal Cross-Foot Break: ${label}`,
                status: ok ? "PASS" : "FAIL",
                severity: ok ? "GREEN" : "RED",
                expectedValue: compSum,
                actualValue: totVal,
                formattedExpected: fmtCurrency(compSum, sheetCurrency),
                formattedActual: fmtCurrency(totVal, sheetCurrency),
                detail: ok
                  ? `Sum of equity component columns (${fmtCurrency(compSum, sheetCurrency)}) ties to ${layout.totalLabel} (${fmtCurrency(totVal, sheetCurrency)}) on "${label}".`
                  : `Equity component columns sum to ${fmtCurrency(compSum, sheetCurrency)}, but ${layout.totalLabel} reports ${fmtCurrency(totVal, sheetCurrency)} on "${label}" (variance ${fmtCurrency(diff, sheetCurrency)}).`,
                refs,
              });
            }
          }

          // RT39-02: Also verify intermediate Parent Stockholders' Equity subtotal (Sum(Parent cols) === Parent Subtotal AND Parent Subtotal + NCI === Total Equity)!
          if (layout.parentSubtotalCol && parentCols.length >= 2) {
            const parCell = grid.get(`${r}:${layout.parentSubtotalCol.col}`);
            const parRaw = parCell ? getNumericFromCell(parCell) : null;
            if (parCell && parRaw !== null) {
              const parVal = parRaw * sheetScale;
              let parSum = 0;
              let anyPar = false;
              const parRefs: EquityCellRef[] = [];
              for (const cc of parentCols) {
                const cell = grid.get(`${r}:${cc.col}`);
                if (!cell) continue;
                const num = getNumericFromCell(cell);
                if (num === null) continue;
                anyPar = true;
                const v = num * (cc.colScale ?? sheetScale);
                parSum += cc.isContraCol && positiveContraMode ? -v : v;
                parRefs.push({ sheet: sheet.name, address: cell.address, label: `${label} (${cc.label})` });
              }
              if (anyPar) {
                parRefs.push({ sheet: sheet.name, address: parCell.address, label: `${label} (${layout.parentSubtotalCol.label})` });
                const diff = Math.abs(parVal - parSum);
                const ok = diff <= moneyTol;
                pushCheck({
                  kind: "EQ_HORIZONTAL_PROOF",
                  accountKey: `MATRIX_PARENT_ROW_${r}`,
                  sheet: sheet.name,
                  title: ok
                    ? `Parent Equity Subtotal Proof: ${label}`
                    : `Parent Equity Subtotal Break: ${label}`,
                  status: ok ? "PASS" : "FAIL",
                  severity: ok ? "GREEN" : "RED",
                  expectedValue: parSum,
                  actualValue: parVal,
                  formattedExpected: fmtCurrency(parSum, sheetCurrency),
                  formattedActual: fmtCurrency(parVal, sheetCurrency),
                  detail: ok
                    ? `Parent equity components (${fmtCurrency(parSum, sheetCurrency)}) tie to ${layout.parentSubtotalCol.label} (${fmtCurrency(parVal, sheetCurrency)}) on "${label}".`
                    : `Parent equity components sum to ${fmtCurrency(parSum, sheetCurrency)}, but ${layout.parentSubtotalCol.label} reports ${fmtCurrency(parVal, sheetCurrency)} on "${label}".`,
                  refs: parRefs,
                });
              }

              // Parent Subtotal + NCI === Total Equity
              if (totCell && totRaw !== null && nciCols.length > 0) {
                const totVal = totRaw * sheetScale;
                let nciSum = 0;
                const bridgeRefs: EquityCellRef[] = [
                  { sheet: sheet.name, address: parCell.address, label: `${label} (${layout.parentSubtotalCol.label})` },
                ];
                for (const nc of nciCols) {
                  const nCell = grid.get(`${r}:${nc.col}`);
                  const nVal = nCell ? getNumericFromCell(nCell) : null;
                  if (nCell && nVal !== null) {
                    nciSum += nVal * (nc.colScale ?? sheetScale);
                    bridgeRefs.push({ sheet: sheet.name, address: nCell.address, label: `${label} (${nc.label})` });
                  }
                }
                bridgeRefs.push({ sheet: sheet.name, address: totCell.address, label: `${label} (${layout.totalLabel})` });
                const expTot = parVal + nciSum;
                const diff = Math.abs(totVal - expTot);
                const ok = diff <= moneyTol;
                pushCheck({
                  kind: "EQ_HORIZONTAL_PROOF",
                  accountKey: `MATRIX_NCI_BRIDGE_${r}`,
                  sheet: sheet.name,
                  title: ok
                    ? `Parent Equity + NCI = Total Equity: ${label}`
                    : `Parent Equity + NCI Bridge Break: ${label}`,
                  status: ok ? "PASS" : "FAIL",
                  severity: ok ? "GREEN" : "RED",
                  expectedValue: expTot,
                  actualValue: totVal,
                  formattedExpected: fmtCurrency(expTot, sheetCurrency),
                  formattedActual: fmtCurrency(totVal, sheetCurrency),
                  detail: ok
                    ? `${layout.parentSubtotalCol.label} (${fmtCurrency(parVal, sheetCurrency)}) + NCI (${fmtCurrency(nciSum, sheetCurrency)}) ties to ${layout.totalLabel} (${fmtCurrency(totVal, sheetCurrency)}).`
                    : `${layout.parentSubtotalCol.label} + NCI equals ${fmtCurrency(expTot, sheetCurrency)}, but ${layout.totalLabel} reports ${fmtCurrency(totVal, sheetCurrency)}.`,
                  refs: bridgeRefs,
                });
              }
            }
          }
        }

        // Vertical Column Rollforward state machine!
        // RT39-03: Treat "Opening Balance, as adjusted" as an end-of-adjustment checkpoint when activeBlock already exists, then re-seed!
        const treatAsEnd = isEndRow || (isGenericBalRow && activeBlock !== null) || (isAdjustedOpenRow && activeBlock !== null);
        const treatAsBeg = isBegRow || (isGenericBalRow && activeBlock === null) || (isAdjustedOpenRow && activeBlock === null);

        if (treatAsEnd && activeBlock !== null) {
          for (const colInfo of allNumericCols) {
            if (activeBlock.hasErrByCol.has(colInfo.col)) continue;
            const beg = activeBlock.begVals.get(colInfo.col);
            const act = activeBlock.actSums.get(colInfo.col);
            const endCell = grid.get(`${r}:${colInfo.col}`);
            const endRaw = endCell ? getNumericFromCell(endCell) : null;
            if (!beg || !endCell || endRaw === null) continue;
            const sc = colInfo.scale;
            const endVal = endRaw * sc;
            const expEnd = beg.val + (act?.sum ?? 0);
            const tol = colInfo.isSharesCol ? Math.max(1, sc * 0.01) : moneyTol;
            const diff = Math.abs(endVal - expEnd);
            const ok = diff <= tol;
            const fmtVal = (v: number) => (colInfo.isSharesCol ? fmtShares(v) : fmtCurrency(v, sheetCurrency));
            pushCheck({
              kind: "EQ_VERTICAL_ROLLFORWARD_PROOF",
              accountKey: `MATRIX_COL_${colInfo.col}`,
              sheet: sheet.name,
              title: ok
                ? `Equity Column Rollforward: ${colInfo.label} (${activeBlock.begLabel} -> ${label})`
                : `Equity Column Rollforward Break: ${colInfo.label} (${activeBlock.begLabel} -> ${label})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expEnd,
              actualValue: endVal,
              formattedExpected: fmtVal(expEnd),
              formattedActual: fmtVal(endVal),
              detail: ok
                ? `${colInfo.label}: Beginning (${fmtVal(beg.val)}) + Activity (${fmtVal(act?.sum ?? 0)}) ties to Ending (${fmtVal(endVal)}).`
                : `${colInfo.label}: Expected Ending ${fmtVal(expEnd)}, but statement reports ${fmtVal(endVal)} (variance ${fmtVal(diff)}).`,
              refs: [beg.ref, ...(act?.refs ?? []), { sheet: sheet.name, address: endCell.address, label: `${label} (${colInfo.label})` }],
            });

            // Capture latest Ending Total Equity, Retained Earnings & Treasury Stock for summary cards (with native currency!)
            if (colInfo.col === layout.totalCol) {
              latestMatrixEndTotalEquity = endVal;
              latestMatrixEndTotalEquityCcy = sheetCurrency;
              if (endVal < -moneyTol) {
                pushCheck({
                  kind: "EQ_DIVIDEND_BUYBACK_PROOF",
                  accountKey: "CAPITAL_DEFICIENCY",
                  sheet: sheet.name,
                  title: `Stockholders' Equity Capital Deficiency Watch (${label})`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 0,
                  actualValue: endVal,
                  formattedExpected: `>= ${fmtCurrency(0, sheetCurrency)}`,
                  formattedActual: fmtCurrency(endVal, sheetCurrency),
                  detail: `Total Stockholders' Equity (${fmtCurrency(endVal, sheetCurrency)}) is negative (capital deficiency / accumulated deficit exceeds paid-in capital).`,
                  refs: [{ sheet: sheet.name, address: endCell.address, label: `${label} (${colInfo.label})` }],
                });
              }
            } else if (/\b(?:retained\s+earnings|accumulated\s+deficit)\b/i.test(colInfo.label)) {
              latestMatrixEndRe = endVal;
              latestMatrixEndReCcy = sheetCurrency;
            } else if (colInfo.isContraCol) {
              latestMatrixEndTreasury = endVal;
              latestMatrixEndTreasuryCcy = sheetCurrency;
              if (endVal > moneyTol && !positiveContraMode) {
                pushCheck({
                  kind: "EQ_DIVIDEND_BUYBACK_PROOF",
                  accountKey: "TREASURY_SIGN",
                  sheet: sheet.name,
                  title: `Positive Treasury Stock Contra-Equity Sign Watch (${label})`,
                  status: "WARNING",
                  severity: "AMBER",
                  expectedValue: 0,
                  actualValue: endVal,
                  formattedExpected: `<= ${fmtCurrency(0, sheetCurrency)} (contra-equity)`,
                  formattedActual: fmtCurrency(endVal, sheetCurrency),
                  detail: `Treasury Stock (${fmtCurrency(endVal, sheetCurrency)}) is positive; verify contra-equity sign convention under ASC 505-30.`,
                  refs: [{ sheet: sheet.name, address: endCell.address, label: `${label} (${colInfo.label})` }],
                });
              }
            }
          }
          // Multi-year stacked matrix: this Ending Balance (or Adjusted Opening Balance) row ALSO seeds the next block!
          const nextBegVals = new Map<number, { val: number; ref: EquityCellRef }>();
          for (const colInfo of allNumericCols) {
            const c = grid.get(`${r}:${colInfo.col}`);
            const n = c ? getNumericFromCell(c) : null;
            if (c && n !== null) {
              nextBegVals.set(colInfo.col, { val: n * colInfo.scale, ref: { sheet: sheet.name, address: c.address, label: `${label} (${colInfo.label})` } });
            }
          }
          activeBlock = {
            begLabel: label,
            begRow: r,
            begVals: nextBegVals,
            actSums: new Map(),
            hasErrByCol: new Set(),
          };
        } else if (treatAsBeg) {
          const begVals = new Map<number, { val: number; ref: EquityCellRef }>();
          for (const colInfo of allNumericCols) {
            const c = grid.get(`${r}:${colInfo.col}`);
            const n = c ? getNumericFromCell(c) : null;
            if (c && n !== null) {
              begVals.set(colInfo.col, { val: n * colInfo.scale, ref: { sheet: sheet.name, address: c.address, label: `${label} (${colInfo.label})` } });
            }
          }
          activeBlock = {
            begLabel: label,
            begRow: r,
            begVals,
            actSums: new Map(),
            hasErrByCol: new Set(),
          };
        } else if (activeBlock !== null && !isSubtotalActivityRow) {
          for (const colInfo of allNumericCols) {
            const c = grid.get(`${r}:${colInfo.col}`);
            const n = c ? getNumericFromCell(c) : null;
            if (c && n !== null) {
              const prev = activeBlock.actSums.get(colInfo.col) ?? { sum: 0, count: 0, refs: [] };
              prev.sum += n * colInfo.scale;
              prev.count += 1;
              prev.refs.push({ sheet: sheet.name, address: c.address, label: `${label} (${colInfo.label})` });
              activeBlock.actSums.set(colInfo.col, prev);
            }
          }
        }
      }
    }

    // ── PATH B: Multi-Period Retained Earnings, AOCI, Treasury Stock & Share Count Reconciliation Schedule ──
    // RT39-11: Scan past Row 15 (up to 150) skipping Path A rows so a combined Matrix + Share Rollforward tab is always discovered!
    let headerRow = -1;
    let periods: Array<{ col: number; label: string }> = [];
    for (let r = 1; r <= Math.min(maxRow, 150); r++) {
      if (pathAConsumedRows.has(r) || (layout && (r === layout.headerRow || r === layout.headerRow - 1))) continue;
      const rp: Array<{ col: number; label: string }> = [];
      for (let c = labelCol + 1; c <= Math.min(maxCol, 40); c++) {
        const cell = grid.get(`${r}:${c}`);
        if (!cell) continue;
        const num = getNumericFromCell(cell);
        const str = getStringFromCell(cell);
        if (num !== null && Number.isInteger(num) && num >= 1990 && num <= 2099 && !str) {
          rp.push({ col: c, label: `FY ${num}` });
        } else if (str && isLikelyPeriodHeader(str)) {
          rp.push({ col: c, label: str });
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
    if (periods.length === 0) continue;

    const seriesByCol = new Map<number, Map<EqSeriesKey, ExtractedEqCell>>();
    const errorCellsByCol = new Map<number, Map<EqSeriesKey, { errCode: string; label: string; ref: EquityCellRef }>>();
    const matchedKeys = new Set<EqSeriesKey>();
    // RT39-01: NEVER seed secHint from bannerText (rows 1..4)! Start clean as DEFAULT and reset on unrecognized section headers!
    let secHint: EqSectionHint = "DEFAULT";
    // RT39-14: Do NOT false-activate on a generic Balance Sheet merely mentioning "Stockholders' Equity" in the banner!
    let hasEqAnchor =
      !isBalanceSheetBanner &&
      /\b(?:statement\s+of\s+(?:changes\s+in\s+|consolidated\s+)?(?:stockholders'?\s+|shareholders'?\s+)?equity|retained\s+earnings\s+rollforward|treasury\s+stock\s+rollforward|asc\s*505|common\s+shares?\s+rollforward|share\s+capital\s+rollforward)\b/i.test(
        bannerText,
      );

    for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 400); r++) {
      if (pathAConsumedRows.has(r) || (layout && r === layout.headerRow)) continue;
      const c1 = grid.get(`${r}:${labelCol}`);
      const label = c1 ? getStringFromCell(c1) : "";
      if (!label) continue;

      const hasNumeric = periods.some((p) => {
        const cell = grid.get(`${r}:${p.col}`);
        return cell && (getNumericFromCell(cell) !== null || getCellErrorString(cell) !== null);
      });
      if (!hasNumeric) {
        const sh = detectEqSectionHint(label);
        if (sh) {
          secHint = sh;
          hasEqAnchor = true;
        } else {
          // Reset section hint when entering a non-equity section header (e.g. "Cash Summary")!
          secHint = "DEFAULT";
        }
        continue;
      }

      const key = classifyEqLabel(label, secHint);
      if (!key) continue;
      if (
        key === "BEG_RE" ||
        key === "END_RE" ||
        key === "BEG_AOCI" ||
        key === "END_AOCI" ||
        key === "BEG_TREASURY" ||
        key === "END_TREASURY" ||
        key === "SHARES_ISSUED" ||
        key === "TREASURY_SHARES" ||
        key === "BEG_SHARES_OUTSTANDING" ||
        key === "END_SHARES_OUTSTANDING"
      ) {
        hasEqAnchor = true;
      }

      // RT39-06: Dedicated share-count scale resolution vs monetary scale vs per-share (always scale 1)!
      let effSc: number;
      if (PER_SHARE_KEYS.has(key)) {
        effSc = 1;
      } else if (SHARE_COUNT_KEYS.has(key)) {
        const rowShareSc = detectShareUnitScaleFromText(label, false);
        effSc = rowShareSc !== null ? rowShareSc : shareSheetScale;
      } else {
        const rowSc = detectUnitScaleFromText(label);
        effSc = rowSc !== 1 ? rowSc : sheetScale;
      }

      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell) continue;
        if (isPercentFormatCode(cell.numFmt)) continue;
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
        const val = num * effSc;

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
            scale: effSc,
            label,
            ref: { sheet: sheet.name, address: cell.address, label },
          });
          matchedKeys.add(key);
        } else if (ADDITIVE_EQ_KEYS.has(key)) {
          existing.value += val;
          existing.rawNumber += num;
          existing.extraRefs = [...(existing.extraRefs ?? []), { sheet: sheet.name, address: cell.address, label }];
        }
      }
    }

    if (!hasEqAnchor || matchedKeys.size < 2) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = sheetCurrency;
    seenCurrencies.add(sheetCurrency);
    if (primaryStandard === "ASC 505 / IAS 1" && sheetStd !== "ASC 505 / IAS 1") {
      primaryStandard = sheetStd;
    }

    const timeline: Array<{
      period: string;
      parsed: NonNullable<ReturnType<typeof parsePureTemporalPeriod>>;
      begRe?: ExtractedEqCell;
      endRe?: ExtractedEqCell;
      begAoci?: ExtractedEqCell;
      endAoci?: ExtractedEqCell;
      begTr?: ExtractedEqCell;
      endTr?: ExtractedEqCell;
      begSh?: ExtractedEqCell;
      endSh?: ExtractedEqCell;
    }> = [];
    const seenTemporalKeys = new Set<string>();

    for (const pInfo of periods) {
      const col = pInfo.col;
      const period = pInfo.label;
      const m = seriesByCol.get(col) ?? new Map<EqSeriesKey, ExtractedEqCell>();
      const errs = errorCellsByCol.get(col) ?? new Map<EqSeriesKey, { errCode: string; label: string; ref: EquityCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "EQ_EVAL_ERROR",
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
      const hasErr = (...keys: EqSeriesKey[]) => keys.some((k) => errs.has(k));

      const snapRefs: EquityCellRef[] = [];
      for (const v of m.values()) snapRefs.push(...allRefs(v));

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        begRetainedEarnings: m.get("BEG_RE")?.value,
        netIncome: m.get("NET_INCOME")?.value,
        dividendsDeclared: m.get("DIVIDENDS_DECLARED")?.value,
        reOtherAdj: m.get("RE_OTHER_ADJ")?.value,
        endRetainedEarnings: m.get("END_RE")?.value,
        begAoci: m.get("BEG_AOCI")?.value,
        netOci: m.get("NET_OCI")?.value,
        endAoci: m.get("END_AOCI")?.value,
        begTreasuryStock: m.get("BEG_TREASURY")?.value,
        shareRepurchasesDollars: m.get("SHARE_REPURCHASES_DOLLARS")?.value,
        treasuryReissuancesDollars: m.get("TREASURY_REISSUANCES_DOLLARS")?.value,
        endTreasuryStock: m.get("END_TREASURY")?.value,
        commonStockDollars: m.get("COMMON_STOCK_DOLLARS")?.value,
        apicDollars: m.get("APIC_DOLLARS")?.value,
        endTotalEquity: m.get("END_TOTAL_EQUITY")?.value,
        parValuePerShare: m.get("PAR_VALUE_PER_SHARE")?.value,
        sharesIssued: m.get("SHARES_ISSUED")?.value,
        treasuryShares: m.get("TREASURY_SHARES")?.value,
        begSharesOutstanding: m.get("BEG_SHARES_OUTSTANDING")?.value,
        sharesIssuedInPeriod: m.get("SHARES_ISSUED_IN_PERIOD")?.value,
        sharesRepurchasedInPeriod: m.get("SHARES_REPURCHASED_IN_PERIOD")?.value,
        endSharesOutstanding: m.get("END_SHARES_OUTSTANDING")?.value,
        avgRepurchasePrice: m.get("AVG_REPURCHASE_PRICE")?.value,
        refs: snapRefs,
      });

      const parsedP = parsePureTemporalPeriod(period);
      if (parsedP) {
        const tk = `${parsedP.granularity}:${parsedP.seq}`;
        if (seenTemporalKeys.has(tk)) {
          warnings.push(`Duplicate temporal period header "${period}" detected on sheet "${sheet.name}"; carryforward verified on the first occurrence.`);
        } else {
          seenTemporalKeys.add(tk);
          timeline.push({
            period,
            parsed: parsedP,
            begRe: m.get("BEG_RE"),
            endRe: m.get("END_RE"),
            begAoci: m.get("BEG_AOCI"),
            endAoci: m.get("END_AOCI"),
            begTr: m.get("BEG_TREASURY"),
            endTr: m.get("END_TREASURY"),
            begSh: m.get("BEG_SHARES_OUTSTANDING"),
            endSh: m.get("END_SHARES_OUTSTANDING"),
          });
        }
      }

      // ── CHECK 2B: Retained Earnings Rollforward Proof ──
      const begRe = m.get("BEG_RE");
      const ni = m.get("NET_INCOME");
      const divs = m.get("DIVIDENDS_DECLARED");
      const reAdj = m.get("RE_OTHER_ADJ");
      const endRe = m.get("END_RE");
      if (!hasErr("BEG_RE", "NET_INCOME", "DIVIDENDS_DECLARED", "RE_OTHER_ADJ", "END_RE") && begRe && endRe && (ni || divs || reAdj)) {
        const expEndRe = begRe.value + (ni?.value ?? 0) + outflowImpact(divs) + (reAdj?.value ?? 0);
        const diff = Math.abs(endRe.value - expEndRe);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EQ_VERTICAL_ROLLFORWARD_PROOF",
          accountKey: "RE",
          sheet: sheet.name,
          period,
          title: ok ? `Retained Earnings Rollforward (${period})` : `Retained Earnings Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndRe,
          actualValue: endRe.value,
          formattedExpected: fmtCurrency(expEndRe, sheetCurrency),
          formattedActual: fmtCurrency(endRe.value, sheetCurrency),
          detail: ok
            ? `Beg Retained Earnings (${fmtCurrency(begRe.value, sheetCurrency)}) + Net Income − Dividends ties to Ending Retained Earnings (${fmtCurrency(endRe.value, sheetCurrency)}).`
            : `Expected Ending Retained Earnings ${fmtCurrency(expEndRe, sheetCurrency)}, but schedule reports ${fmtCurrency(endRe.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(begRe), ...allRefs(ni), ...allRefs(divs), ...allRefs(reAdj), ...allRefs(endRe)],
        });
      }

      // ── CHECK 2C: AOCI Rollforward Proof ──
      const begAoci = m.get("BEG_AOCI");
      const netOci = m.get("NET_OCI");
      const endAoci = m.get("END_AOCI");
      if (!hasErr("BEG_AOCI", "NET_OCI", "END_AOCI") && begAoci && netOci && endAoci) {
        const expEndAoci = begAoci.value + netOci.value;
        const diff = Math.abs(endAoci.value - expEndAoci);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EQ_VERTICAL_ROLLFORWARD_PROOF",
          accountKey: "AOCI",
          sheet: sheet.name,
          period,
          title: ok ? `AOCI Rollforward Proof (${period})` : `AOCI Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndAoci,
          actualValue: endAoci.value,
          formattedExpected: fmtCurrency(expEndAoci, sheetCurrency),
          formattedActual: fmtCurrency(endAoci.value, sheetCurrency),
          detail: ok
            ? `Beg AOCI (${fmtCurrency(begAoci.value, sheetCurrency)}) + Net OCI (${fmtCurrency(netOci.value, sheetCurrency)}) ties to Ending AOCI (${fmtCurrency(endAoci.value, sheetCurrency)}).`
            : `Expected Ending AOCI ${fmtCurrency(expEndAoci, sheetCurrency)}, but schedule reports ${fmtCurrency(endAoci.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(begAoci), ...allRefs(netOci), ...allRefs(endAoci)],
        });
      }

      // ── CHECK 2D: Treasury Stock Rollforward ($) Proof ──
      const begTr = m.get("BEG_TREASURY");
      const repD = m.get("SHARE_REPURCHASES_DOLLARS");
      const reissD = m.get("TREASURY_REISSUANCES_DOLLARS");
      const endTr = m.get("END_TREASURY");
      if (!hasErr("BEG_TREASURY", "SHARE_REPURCHASES_DOLLARS", "TREASURY_REISSUANCES_DOLLARS", "END_TREASURY") && begTr && endTr && (repD || reissD)) {
        // RT39-09: Handle full retirement/reissuance to $0 on positive cost-basis schedules (`begTr > 0 && endTr >= 0` OR `endTr > 0`)!
        const isPosPresentation = (begTr.value > moneyTol && endTr.value >= -moneyTol) || endTr.value > moneyTol;
        const expEndTr = isPosPresentation
          ? begTr.value + Math.abs(repD?.value ?? 0) - Math.abs(reissD?.value ?? 0)
          : begTr.value - Math.abs(repD?.value ?? 0) + Math.abs(reissD?.value ?? 0);
        const diff = Math.abs(endTr.value - expEndTr);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EQ_VERTICAL_ROLLFORWARD_PROOF",
          accountKey: "TREASURY",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 505-30 Treasury Stock Rollforward (${period})` : `ASC 505-30 Treasury Stock Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndTr,
          actualValue: endTr.value,
          formattedExpected: fmtCurrency(expEndTr, sheetCurrency),
          formattedActual: fmtCurrency(endTr.value, sheetCurrency),
          detail: ok
            ? `Beg Treasury Stock (${fmtCurrency(begTr.value, sheetCurrency)}) + Activity ties to Ending Treasury Stock (${fmtCurrency(endTr.value, sheetCurrency)}).`
            : `Expected Ending Treasury Stock ${fmtCurrency(expEndTr, sheetCurrency)}, but schedule reports ${fmtCurrency(endTr.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(begTr), ...allRefs(repD), ...allRefs(reissD), ...allRefs(endTr)],
        });
      }

      // ── CHECK 3A: Common Shares Issued − Treasury Shares === Shares Outstanding ──
      const shIssued = m.get("SHARES_ISSUED");
      const shTreas = m.get("TREASURY_SHARES");
      const shEndOut = m.get("END_SHARES_OUTSTANDING");
      const shScale = shIssued?.scale ?? shEndOut?.scale ?? shTreas?.scale ?? shareSheetScale;
      const shTol = Math.max(1, shScale * 0.01);
      if (!hasErr("SHARES_ISSUED", "TREASURY_SHARES", "END_SHARES_OUTSTANDING") && shIssued && shTreas && shEndOut) {
        const treasMag = Math.abs(shTreas.value);
        if (shIssued.value < -shTol) {
          pushCheck({
            kind: "EQ_SHARE_COUNT_PROOF",
            accountKey: "SHARES_ISSUED",
            sheet: sheet.name,
            period,
            title: `Negative Shares Issued (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: 0,
            actualValue: shIssued.value,
            formattedExpected: ">= 0 sh",
            formattedActual: fmtShares(shIssued.value),
            detail: `Common Shares Issued (${fmtShares(shIssued.value)}) cannot be negative.`,
            refs: allRefs(shIssued),
          });
        } else if (treasMag > shIssued.value + shTol) {
          pushCheck({
            kind: "EQ_SHARE_COUNT_PROOF",
            accountKey: "SHARES_TREASURY_EXCEEDS_ISSUED",
            sheet: sheet.name,
            period,
            title: `Treasury Shares Exceed Shares Issued (${period})`,
            status: "FAIL",
            severity: "RED",
            expectedValue: shIssued.value,
            actualValue: treasMag,
            formattedExpected: `<= ${fmtShares(shIssued.value)}`,
            formattedActual: fmtShares(treasMag),
            detail: `Treasury Shares (${fmtShares(treasMag)}) cannot exceed Shares Issued (${fmtShares(shIssued.value)}).`,
            refs: [...allRefs(shIssued), ...allRefs(shTreas)],
          });
        }
        const expOut = shIssued.value - treasMag;
        const diff = Math.abs(shEndOut.value - expOut);
        const ok = diff <= shTol;
        pushCheck({
          kind: "EQ_SHARE_COUNT_PROOF",
          accountKey: "SHARES_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok
            ? `ASC 505 Shares Issued − Treasury = Shares Outstanding (${period})`
            : `ASC 505 Share Count Reconciliation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expOut,
          actualValue: shEndOut.value,
          formattedExpected: fmtShares(expOut),
          formattedActual: fmtShares(shEndOut.value),
          detail: ok
            ? `Shares Issued (${fmtShares(shIssued.value)}) − Treasury Shares (${fmtShares(treasMag)}) ties to Shares Outstanding (${fmtShares(shEndOut.value)}).`
            : `Expected Shares Outstanding ${fmtShares(expOut)}, but schedule reports ${fmtShares(shEndOut.value)} (variance ${fmtShares(diff)}).`,
          refs: [...allRefs(shIssued), ...allRefs(shTreas), ...allRefs(shEndOut)],
        });
      }

      // ── CHECK 3B: Shares Outstanding Rollforward (Beg + Issued - Repurchased === End) ──
      const shBegOut = m.get("BEG_SHARES_OUTSTANDING");
      const shNew = m.get("SHARES_ISSUED_IN_PERIOD");
      const shRep = m.get("SHARES_REPURCHASED_IN_PERIOD");
      if (!hasErr("BEG_SHARES_OUTSTANDING", "SHARES_ISSUED_IN_PERIOD", "SHARES_REPURCHASED_IN_PERIOD", "END_SHARES_OUTSTANDING") && shBegOut && shEndOut && (shNew || shRep)) {
        const expEndSh = shBegOut.value + Math.abs(shNew?.value ?? 0) - Math.abs(shRep?.value ?? 0);
        const diff = Math.abs(shEndOut.value - expEndSh);
        const ok = diff <= shTol;
        pushCheck({
          kind: "EQ_SHARE_COUNT_PROOF",
          accountKey: "SHARES",
          sheet: sheet.name,
          period,
          title: ok ? `Common Shares Outstanding Rollforward (${period})` : `Common Shares Outstanding Rollforward Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEndSh,
          actualValue: shEndOut.value,
          formattedExpected: fmtShares(expEndSh),
          formattedActual: fmtShares(shEndOut.value),
          detail: ok
            ? `Beg Shares (${fmtShares(shBegOut.value)}) + Issued (${fmtShares(Math.abs(shNew?.value ?? 0))}) − Repurchased (${fmtShares(Math.abs(shRep?.value ?? 0))}) ties to Ending Shares (${fmtShares(shEndOut.value)}).`
            : `Expected Ending Shares Outstanding ${fmtShares(expEndSh)}, but schedule reports ${fmtShares(shEndOut.value)} (variance ${fmtShares(diff)}).`,
          refs: [...allRefs(shBegOut), ...allRefs(shNew), ...allRefs(shRep), ...allRefs(shEndOut)],
        });
      }

      // ── CHECK 3C: Common Stock Par Value Proof (Shares Issued * Par Value === Common Stock $) ──
      const parVal = m.get("PAR_VALUE_PER_SHARE");
      const csDollars = m.get("COMMON_STOCK_DOLLARS");
      if (!hasErr("SHARES_ISSUED", "PAR_VALUE_PER_SHARE", "COMMON_STOCK_DOLLARS") && shIssued && parVal && csDollars && parVal.value > 0) {
        const expCs = shIssued.value * parVal.value;
        const diff = Math.abs(csDollars.value - expCs);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EQ_SHARE_COUNT_PROOF",
          accountKey: "PAR_VALUE",
          sheet: sheet.name,
          period,
          title: ok ? `Common Stock Par Value Proof (Shares × Par) (${period})` : `Common Stock Par Value Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCs,
          actualValue: csDollars.value,
          formattedExpected: fmtCurrency(expCs, sheetCurrency),
          formattedActual: fmtCurrency(csDollars.value, sheetCurrency),
          detail: ok
            ? `Shares Issued (${fmtShares(shIssued.value)}) × Par Value (${currencySymbol(sheetCurrency)}${parVal.value.toFixed(4)}) ties to Common Stock (${fmtCurrency(csDollars.value, sheetCurrency)}).`
            : `Expected Common Stock at par ${fmtCurrency(expCs, sheetCurrency)}, but schedule reports ${fmtCurrency(csDollars.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(shIssued), ...allRefs(parVal), ...allRefs(csDollars)],
        });
      }

      // ── CHECK 4A: Share Repurchase Cost Proof (Shares Repurchased * Avg Price === Repurchase $) ──
      const avgPx = m.get("AVG_REPURCHASE_PRICE");
      if (!hasErr("SHARES_REPURCHASED_IN_PERIOD", "AVG_REPURCHASE_PRICE", "SHARE_REPURCHASES_DOLLARS") && shRep && avgPx && repD && avgPx.value > 0) {
        const expCost = Math.abs(shRep.value) * avgPx.value;
        const actCost = Math.abs(repD.value);
        const diff = Math.abs(actCost - expCost);
        // RT39-08: Recognize half-cent per-share rounding tolerance (`0.005 * |shares|`) so 2-decimal reported avg prices (e.g. $16.67) produce WARNING/PASS instead of catastrophic CRITICAL break!
        const roundingTol = Math.abs(shRep.value) * 0.005;
        const ok = diff <= moneyTol;
        const withinRounding = !ok && diff <= Math.max(moneyTol, roundingTol);
        pushCheck({
          kind: "EQ_DIVIDEND_BUYBACK_PROOF",
          accountKey: "BUYBACK_COST",
          sheet: sheet.name,
          period,
          title: ok
            ? `Share Repurchase Cost Proof (Shares × Avg Price) (${period})`
            : withinRounding
              ? `Share Repurchase Cost Rounding Watch (${period})`
              : `Share Repurchase Cost Break (${period})`,
          status: ok ? "PASS" : withinRounding ? "WARNING" : "FAIL",
          severity: ok ? "GREEN" : withinRounding ? "AMBER" : "RED",
          expectedValue: expCost,
          actualValue: actCost,
          formattedExpected: fmtCurrency(expCost, sheetCurrency),
          formattedActual: fmtCurrency(actCost, sheetCurrency),
          detail: ok
            ? `Shares Repurchased (${fmtShares(Math.abs(shRep.value))}) × Avg Price (${fmtCurrency(avgPx.value, sheetCurrency)}) ties to Repurchase Cost (${fmtCurrency(actCost, sheetCurrency)}).`
            : withinRounding
              ? `Shares Repurchased × 2-decimal Avg Price (${fmtCurrency(expCost, sheetCurrency)}) differs from Repurchase Cost (${fmtCurrency(actCost, sheetCurrency)}) by ${fmtCurrency(diff, sheetCurrency)}, within 0.5¢/share average-price rounding.`
              : `Expected Share Repurchase Cost ${fmtCurrency(expCost, sheetCurrency)}, but schedule reports ${fmtCurrency(actCost, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [...allRefs(shRep), ...allRefs(avgPx), ...allRefs(repD)],
        });
      }

      // ── CHECK 4B: Capital Deficiency Watch on Ending Total Equity < 0 ──
      const endTotEq = m.get("END_TOTAL_EQUITY");
      if (!hasErr("END_TOTAL_EQUITY") && endTotEq && endTotEq.value < -moneyTol) {
        pushCheck({
          kind: "EQ_DIVIDEND_BUYBACK_PROOF",
          accountKey: "CAPITAL_DEFICIENCY",
          sheet: sheet.name,
          period,
          title: `Stockholders' Equity Capital Deficiency Watch (${period})`,
          status: "WARNING",
          severity: "AMBER",
          expectedValue: 0,
          actualValue: endTotEq.value,
          formattedExpected: `>= ${fmtCurrency(0, sheetCurrency)}`,
          formattedActual: fmtCurrency(endTotEq.value, sheetCurrency),
          detail: `Ending Stockholders' Equity (${fmtCurrency(endTotEq.value, sheetCurrency)}) is negative (capital deficiency).`,
          refs: allRefs(endTotEq),
        });
      }
    }

    // Chronological Multi-Period Opening Carryforward Proofs (Retained Earnings, AOCI, Treasury Stock, Shares Outstanding)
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

        if (prev.endRe && next.begRe) {
          const diff = Math.abs(next.begRe.value - prev.endRe.value);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "EQ_VERTICAL_ROLLFORWARD_PROOF",
            accountKey: "RE",
            sheet: sheet.name,
            period: next.period,
            title: ok
              ? `Retained Earnings Opening Carryforward (${prev.period} -> ${next.period})`
              : `Retained Earnings Opening Carryforward Break (${prev.period} -> ${next.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.endRe.value,
            actualValue: next.begRe.value,
            formattedExpected: fmtCurrency(prev.endRe.value, sheetCurrency),
            formattedActual: fmtCurrency(next.begRe.value, sheetCurrency),
            detail: ok
              ? `Ending Retained Earnings (${prev.period}: ${fmtCurrency(prev.endRe.value, sheetCurrency)}) carries cleanly into Beginning Retained Earnings (${next.period}).`
              : `Prior Ending Retained Earnings (${prev.period}: ${fmtCurrency(prev.endRe.value, sheetCurrency)}) does not match Beginning Retained Earnings (${next.period}: ${fmtCurrency(next.begRe.value, sheetCurrency)}).`,
            refs: [...allRefs(prev.endRe), ...allRefs(next.begRe)],
          });
        }
        // RT39-09: AOCI Opening Carryforward Proof!
        if (prev.endAoci && next.begAoci) {
          const diff = Math.abs(next.begAoci.value - prev.endAoci.value);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "EQ_VERTICAL_ROLLFORWARD_PROOF",
            accountKey: "AOCI",
            sheet: sheet.name,
            period: next.period,
            title: ok
              ? `AOCI Opening Carryforward (${prev.period} -> ${next.period})`
              : `AOCI Opening Carryforward Break (${prev.period} -> ${next.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.endAoci.value,
            actualValue: next.begAoci.value,
            formattedExpected: fmtCurrency(prev.endAoci.value, sheetCurrency),
            formattedActual: fmtCurrency(next.begAoci.value, sheetCurrency),
            detail: ok
              ? `Ending AOCI (${prev.period}: ${fmtCurrency(prev.endAoci.value, sheetCurrency)}) carries cleanly into Beginning AOCI (${next.period}).`
              : `Prior Ending AOCI (${prev.period}: ${fmtCurrency(prev.endAoci.value, sheetCurrency)}) does not match Beginning AOCI (${next.period}: ${fmtCurrency(next.begAoci.value, sheetCurrency)}).`,
            refs: [...allRefs(prev.endAoci), ...allRefs(next.begAoci)],
          });
        }
        // RT39-09: Treasury Stock ($) Opening Carryforward Proof!
        if (prev.endTr && next.begTr) {
          const diff = Math.abs(next.begTr.value - prev.endTr.value);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "EQ_VERTICAL_ROLLFORWARD_PROOF",
            accountKey: "TREASURY",
            sheet: sheet.name,
            period: next.period,
            title: ok
              ? `Treasury Stock Opening Carryforward (${prev.period} -> ${next.period})`
              : `Treasury Stock Opening Carryforward Break (${prev.period} -> ${next.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.endTr.value,
            actualValue: next.begTr.value,
            formattedExpected: fmtCurrency(prev.endTr.value, sheetCurrency),
            formattedActual: fmtCurrency(next.begTr.value, sheetCurrency),
            detail: ok
              ? `Ending Treasury Stock (${prev.period}: ${fmtCurrency(prev.endTr.value, sheetCurrency)}) carries cleanly into Beginning Treasury Stock (${next.period}).`
              : `Prior Ending Treasury Stock (${prev.period}: ${fmtCurrency(prev.endTr.value, sheetCurrency)}) does not match Beginning Treasury Stock (${next.period}: ${fmtCurrency(next.begTr.value, sheetCurrency)}).`,
            refs: [...allRefs(prev.endTr), ...allRefs(next.begTr)],
          });
        }
        if (prev.endSh && next.begSh) {
          const shTol = Math.max(1, (prev.endSh.scale ?? shareSheetScale) * 0.01);
          const diff = Math.abs(next.begSh.value - prev.endSh.value);
          const ok = diff <= shTol;
          pushCheck({
            kind: "EQ_SHARE_COUNT_PROOF",
            accountKey: "SHARES",
            sheet: sheet.name,
            period: next.period,
            title: ok
              ? `Shares Outstanding Opening Carryforward (${prev.period} -> ${next.period})`
              : `Shares Outstanding Opening Carryforward Break (${prev.period} -> ${next.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: prev.endSh.value,
            actualValue: next.begSh.value,
            formattedExpected: fmtShares(prev.endSh.value),
            formattedActual: fmtShares(next.begSh.value),
            detail: ok
              ? `Ending Shares Outstanding (${prev.period}: ${fmtShares(prev.endSh.value)}) carries cleanly into Beginning Shares (${next.period}).`
              : `Prior Ending Shares (${prev.period}: ${fmtShares(prev.endSh.value)}) does not match Beginning Shares (${next.period}: ${fmtShares(next.begSh.value)}).`,
            refs: [...allRefs(prev.endSh), ...allRefs(next.begSh)],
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
      `Multiple currencies detected across stockholders' equity schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: EquityAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedByTime = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    if (pa && !pb) return 1;
    if (!pa && pb) return -1;
    return a.periodIndex - b.periodIndex;
  });
  const rev = [...sortedByTime].reverse();

  const latestEqSnap = rev.find((s) => s.endTotalEquity !== undefined);
  const latestReSnap = rev.find((s) => s.endRetainedEarnings !== undefined);
  const latestTrSnap = rev.find((s) => s.endTreasuryStock !== undefined);

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      hasEquityMatrix,
      matrixColumnCount: maxMatrixColCount,
      matrixRowCount: matrixRows.length,
      periodCount: schedule.length,
      latestEndTotalEquity: latestEqSnap?.endTotalEquity ?? latestMatrixEndTotalEquity,
      latestEndTotalEquityCurrency: latestEqSnap?.currency ?? latestMatrixEndTotalEquityCcy ?? primaryCurrency ?? wbCurrency,
      latestEndRetainedEarnings: latestReSnap?.endRetainedEarnings ?? latestMatrixEndRe,
      latestEndRetainedEarningsCurrency: latestReSnap?.currency ?? latestMatrixEndReCcy ?? primaryCurrency ?? wbCurrency,
      latestEndTreasuryStock: latestTrSnap?.endTreasuryStock ?? latestMatrixEndTreasury,
      latestEndTreasuryStockCurrency: latestTrSnap?.currency ?? latestMatrixEndTreasuryCcy ?? primaryCurrency ?? wbCurrency,
      latestEndSharesOutstanding: rev.find((s) => s.endSharesOutstanding !== undefined)?.endSharesOutstanding,
    },
    matrixRows,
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

export function buildEquityAuditMemoMarkdown(
  report: EquityAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot ASC 505 / IAS 1 Statement of Stockholders' Equity & Share Count Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${mdCell(report.metrics.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)} · **Matrix Rows:** ${report.metrics.matrixRowCount} · **Schedule Periods:** ${report.metrics.periodCount}`,
  ];
  if (engagement?.engagementPeriod) {
    lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  }
  if (report.metrics.latestEndTotalEquity !== undefined) {
    lines.push(
      `- **Latest Ending Total Stockholders' Equity:** ${fmtCurrency(report.metrics.latestEndTotalEquity, report.metrics.latestEndTotalEquityCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestEndRetainedEarnings !== undefined) {
    lines.push(
      `- **Latest Ending Retained Earnings:** ${fmtCurrency(report.metrics.latestEndRetainedEarnings, report.metrics.latestEndRetainedEarningsCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestEndSharesOutstanding !== undefined) {
    lines.push(`- **Latest Ending Shares Outstanding:** ${fmtShares(report.metrics.latestEndSharesOutstanding)}`);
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
