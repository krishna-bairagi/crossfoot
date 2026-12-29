/**
 * Crossfoot v3.4.0 — Institutional M&A Purchase Price Allocation (ASC 805 PPA / Goodwill & DTL),
 * Sources & Uses, Stock Exchange Ratio & EPS Accretion/Dilution Audit Engine (Round 24 Hardened)!
 *
 * Deterministically audits M&A merger models, fairness-opinion valuation tabs & Big 4 TAS PPA schedules:
 *  1. Sources & Uses Balance Proof: Total Sources === Total Uses
 *  2. Purchase Equity Value & Consideration Mix:
 *     Offer Price * Target Diluted Shares === Purchase Equity Value, Cash + Stock (+ Rollover) === Purchase Equity Value,
 *     Cash % + Stock % (+ Rollover %) === 100% (RT24-10!)
 *  3. ASC 805-740 Deferred Tax Liability (DTL) / Deferred Tax Asset (DTA) Proof:
 *     - Stock Deal: New DTL === (Intangible Write-Up + PP&E Write-Up) * Tax Rate (signed, supports net write-down DTAs — RT24-06!)
 *     - Asset Deal / §338(h)(10) / §336(e): Tax-deductible step-up -> New DTL === 0 (RT24-05!)
 *  4. ASC 805 Goodwill Creation Proof:
 *     New Goodwill === Purchase Equity Value - Target Book Equity + Existing Goodwill Written Off - Intangible Write-Up - PP&E Write-Up + New DTL
 *     (diagnoses Missing DTL in Goodwill, flags Bargain Purchase / Negative Goodwill under ASC 805-30-25-2!)
 *  5. Stock-for-Stock Exchange Ratio & Pro Forma Diluted Share Count Proof:
 *     Accepts both headline (Offer / Acquirer) AND partial-stock blended (Stock% * Offer / Acquirer) exchange ratios (RT24-08!),
 *     auto-detects raw vs scaled share counts (RT24-07!), proves Pro Forma Shares === Acquirer + New Shares Issued
 *  6. Pro Forma Combined Net Income Bridge:
 *     Preserves signed Pre-Tax Synergies / Dis-Synergies (RT24-09!) & detects Untaxed Merger Adjustments!
 *  7. Pro Forma EPS & Accretion / (Dilution) Proof:
 *     Per-share tolerance decoupled from aggregate dollar materiality (RT24-04!)
 *  8. Fail-closed `MERGER_EVAL_ERROR` scanning ALL columns on matched rows (RT24-12!) & strict per-sheet isolation!
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type MergerCheckKind =
  | "SOURCES_USES_BALANCE"
  | "PURCHASE_PRICE_MIX"
  | "ASC805_DTL_CREATION"
  | "ASC805_GOODWILL_PROOF"
  | "EXCHANGE_RATIO_SHARES"
  | "PRO_FORMA_NET_INCOME"
  | "EPS_ACCRETION_DILUTION"
  | "MERGER_EVAL_ERROR";

export type MergerCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface MergerCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface MergerAuditCheck {
  id: string;
  kind: MergerCheckKind;
  sheet?: string;
  title: string;
  status: MergerCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: MergerCellRef[];
}

export interface MergerSummaryMetrics {
  dealStructure?: "STOCK" | "ASSET";
  purchaseEquityValue?: number;
  totalSources?: number;
  totalUses?: number;
  cashConsideration?: number;
  stockConsideration?: number;
  newDtlCreated?: number;
  newGoodwillCreated?: number;
  exchangeRatio?: number;
  newSharesIssued?: number;
  proFormaShares?: number;
  standaloneEps?: number;
  proFormaEps?: number;
  accretionDollars?: number;
  accretionPct?: number;
  verdictLabel?: "ACCRETIVE" | "DILUTIVE" | "BREAKEVEN";
}

export interface MergerAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  sheetEvaluated?: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: MergerSummaryMetrics;
  checks: MergerAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface MergerAuditOptions {
  materiality?: number;
  /** RT24-04: Explicit per-share EPS tolerance (decoupled from aggregate dollar materiality!) */
  perShareMateriality?: number;
  /** RT24-05: Override deal tax structure ("STOCK" creates ASC 805-740 DTL; "ASSET"/338(h)(10) has tax-deductible step-up with $0 DTL) */
  dealStructure?: "STOCK" | "ASSET";
}

type MergerFieldKey =
  | "TOTAL_SOURCES"
  | "TOTAL_USES"
  | "PURCHASE_EQUITY_VALUE"
  | "OFFER_PRICE"
  | "TARGET_SHARES"
  | "CASH_CONSIDERATION"
  | "STOCK_CONSIDERATION"
  | "ROLLOVER_EQUITY"
  | "CASH_MIX_PCT"
  | "STOCK_MIX_PCT"
  | "ROLLOVER_MIX_PCT"
  | "TARGET_BOOK_EQUITY"
  | "EXISTING_GOODWILL"
  | "INTANGIBLE_WRITEUP"
  | "PPE_WRITEUP"
  | "TAX_RATE"
  | "NEW_DTL"
  | "NEW_GOODWILL"
  | "ACQUIRER_SHARE_PRICE"
  | "EXCHANGE_RATIO"
  | "ACQUIRER_SHARES"
  | "NEW_SHARES_ISSUED"
  | "PRO_FORMA_SHARES"
  | "ACQUIRER_NI"
  | "TARGET_NI"
  | "PRETAX_SYNERGIES"
  | "INCREMENTAL_INTEREST"
  | "FOREGONE_INTEREST"
  | "INCREMENTAL_DA"
  | "PRO_FORMA_NI"
  | "STANDALONE_EPS"
  | "PRO_FORMA_EPS"
  | "ACCRETION_DOLLARS"
  | "ACCRETION_PCT";

interface ExtractedMergerCell {
  value: number;
  rawNumber: number;
  ref: MergerCellRef;
}

const SHEET_MERGER_HINT_RE = /\b(merger|m&a|ppa|goodwill|accretion|dilution|acquisition|deal\s+model|pro\s*forma|purchase\s+price)\b/i;
const ASSET_DEAL_HINT_RE = /\b(asset\s+(?:purchase|deal|acquisition)|338\s*\(\s*h\s*\)\s*\(\s*10\s*\)|336\s*\(\s*e\s*\)|tax[\s-]+deductible\s+step[\s-]?up|no\s+dtl)\b/i;
const RAW_SHARE_BANNER_RE = /\bexcept\b[^)]*\bshares?\b|\bexact\s+shares?\b/i;

function normLabel(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

function currencySymbol(currency: string): string {
  if (currency === "EUR") return "€";
  if (currency === "GBP") return "£";
  return "$";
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

function formatPerShare(val: number, currency = "USD"): string {
  const sym = currencySymbol(currency);
  const sign = val < 0 ? "-" : "";
  return `${sign}${sym}${Math.abs(val).toFixed(2)}`;
}

function formatPct(dec: number): string {
  return `${(dec * 100).toFixed(2)}%`;
}

function mdEsc(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

function isErrorVal(v: unknown): string | null {
  if (typeof v === "string" && /^#(DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!)$/.test(v.trim())) {
    return v.trim();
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

// RT24-18: Use `> 1` (NOT `>= 1`) so unformatted `1` (100% cash deal) is NEVER divided to 0.01 (1%)!
function normalizeRateDecimal(raw: number, numFmt?: string, labelText?: string): number {
  if (numFmt && numFmt.includes("%")) return raw;
  const lbl = (labelText ?? "").toLowerCase();
  if (/\(%\)|%\s*$/.test(lbl) && Math.abs(raw) > 1) return raw / 100;
  if (Math.abs(raw) <= 1.0) return raw;
  return raw / 100;
}

const PER_SHARE_OR_RATIO_KEYS = new Set<MergerFieldKey>([
  "OFFER_PRICE",
  "ACQUIRER_SHARE_PRICE",
  "EXCHANGE_RATIO",
  "STANDALONE_EPS",
  "PRO_FORMA_EPS",
  "ACCRETION_DOLLARS",
]);

const SHARE_COUNT_KEYS = new Set<MergerFieldKey>([
  "TARGET_SHARES",
  "ACQUIRER_SHARES",
  "NEW_SHARES_ISSUED",
  "PRO_FORMA_SHARES",
]);

const PERCENT_KEYS = new Set<MergerFieldKey>([
  "CASH_MIX_PCT",
  "STOCK_MIX_PCT",
  "ROLLOVER_MIX_PCT",
  "TAX_RATE",
  "ACCRETION_PCT",
]);

function classifyMergerRow(rawLabel: string): MergerFieldKey | null {
  const s = normLabel(rawLabel).toLowerCase();
  if (!s) return null;

  if (/^total\s+sources(?:\s+of\s+funds)?\b/.test(s)) return "TOTAL_SOURCES";
  if (/^total\s+uses(?:\s+of\s+funds)?\b/.test(s)) return "TOTAL_USES";

  if (/\b(purchase\s+equity\s+value|equity\s+purchase\s+price|offer\s+equity\s+value|total\s+equity\s+consideration|purchase\s+price\s*\(equity\))\b/.test(s)) {
    return "PURCHASE_EQUITY_VALUE";
  }
  if (/\b(offer\s+price(?:\s+per\s+share)?|purchase\s+price\s+per\s+share|bid\s+price\s+per\s+share)\b/.test(s)) {
    return "OFFER_PRICE";
  }
  if (/\b(acquirer\s+share\s+price|buyer\s+share\s+price|acquirer\s+stock\s+price)\b/.test(s)) {
    return "ACQUIRER_SHARE_PRICE";
  }
  if (/\b(exchange\s+ratio|implied\s+exchange\s+ratio)\b/.test(s)) return "EXCHANGE_RATIO";

  if (/\b(target\s+(?:fully\s+)?diluted\s+shares|target\s+shares\s+outstanding)\b/.test(s)) return "TARGET_SHARES";
  if (/\b(acquirer\s+(?:standalone\s+)?(?:diluted\s+)?shares|buyer\s+(?:standalone\s+)?shares)\b/.test(s)) return "ACQUIRER_SHARES";
  if (/\b(new\s+(?:acquirer\s+)?shares\s+issued|shares\s+issued\s+to\s+target|acquisition\s+shares\s+issued)\b/.test(s)) return "NEW_SHARES_ISSUED";
  if (/\b(pro\s*forma\s+(?:diluted\s+)?shares|combined\s+(?:diluted\s+)?shares)\b/.test(s)) return "PRO_FORMA_SHARES";

  if (/\bcash\s*(?:consideration\s*)?(?:mix\s*)?(?:%|percent\b)/.test(s) || /^%\s*cash\b/.test(s)) return "CASH_MIX_PCT";
  if (/\bstock\s*(?:consideration\s*)?(?:mix\s*)?(?:%|percent\b)/.test(s) || /^%\s*stock\b/.test(s)) return "STOCK_MIX_PCT";
  if (/\b(?:rollover|seller\s+note)\s*(?:equity\s*)?(?:mix\s*)?(?:%|percent\b)/.test(s) || /^%\s*rollover\b/.test(s)) {
    return "ROLLOVER_MIX_PCT";
  }
  if (/\b(cash\s+consideration|cash\s+to\s+target|cash\s+paid\s+for\s+equity)\b/.test(s)) return "CASH_CONSIDERATION";
  if (/\b(stock\s+consideration|equity\s+consideration\s+issued|acquirer\s+stock\s+issued)\b/.test(s)) return "STOCK_CONSIDERATION";
  if (/\b(rollover\s+equity|management\s+rollover|seller\s+note)\b/.test(s)) return "ROLLOVER_EQUITY";

  // RT24-11: Check INCREMENTAL_DA BEFORE INTANGIBLE_WRITEUP/PPE_WRITEUP so "Intangible Write-Up Amortization" & "PP&E Write-Up Depreciation" NEVER hijack write-ups!
  if (
    /\b((?:pre[\s-]?tax\s+)?incremental\s+(?:d&a|depreciation|amortization)|write[\s-]?up\s+(?:d&a|amortization|depreciation)|(?:intangible|pp&e|ppe)\s+(?:asset\s+)?write[\s-]?up\s+(?:amortization|depreciation|d&a))\b/.test(
      s,
    )
  ) {
    return "INCREMENTAL_DA";
  }

  if (/\b(target\s+book\s+(?:value(?:\s+of\s+equity)?|equity)|target\s+shareholders?'?\s+equity|book\s+value\s+of\s+target)\b/.test(s)) {
    return "TARGET_BOOK_EQUITY";
  }
  if (/\b(existing\s+(?:target\s+)?goodwill(?:\s+written\s+off)?|target\s+existing\s+goodwill|elimination\s+of\s+(?:target\s+)?goodwill)\b/.test(s)) {
    return "EXISTING_GOODWILL";
  }
  if (
    /\b(intangible(?:s)?\s+(?:asset\s+)?write[\s-]?up|identifiable\s+intangibles?\s+write[\s-]?up|fair\s+value\s+step[\s-]?up\s+intangibles?)\b/.test(s) &&
    !/\b(amortization|depreciation|d&a|expense)\b/.test(s)
  ) {
    return "INTANGIBLE_WRITEUP";
  }
  if (
    /\b(pp&e\s+write[\s-]?up|ppe\s+write[\s-]?up|fixed\s+asset\s+write[\s-]?up|tangible\s+asset\s+write[\s-]?up)\b/.test(s) &&
    !/\b(amortization|depreciation|d&a|expense)\b/.test(s)
  ) {
    return "PPE_WRITEUP";
  }
  if (/\b(marginal\s+tax\s+rate|effective\s+tax\s+rate|combined\s+tax\s+rate|statutory\s+tax\s+rate|deal\s+tax\s+rate|tax\s+rate)\b/.test(s) && !/expense|benefit|liability|asset/.test(s)) {
    return "TAX_RATE";
  }
  if (/\b((?:new|created|ppa)\s+(?:deferred\s+tax\s+liability|dtl)|deferred\s+tax\s+liability\s+(?:created|on\s+write[\s-]?up)|dtl\s+created)\b/.test(s)) {
    return "NEW_DTL";
  }
  if (/\b((?:new|created|pro\s*forma|excess\s+purchase\s+price)\s+goodwill|goodwill\s+created|total\s+new\s+goodwill)\b/.test(s)) {
    return "NEW_GOODWILL";
  }

  if (/\b(acquirer\s+(?:standalone\s+)?net\s+income|buyer\s+(?:standalone\s+)?net\s+income)\b/.test(s)) return "ACQUIRER_NI";
  if (/\b(target\s+(?:standalone\s+)?net\s+income)\b/.test(s)) return "TARGET_NI";
  if (/\b((?:pre[\s-]?tax\s+)?(?:cost\s+|run[\s-]?rate\s+|revenue\s+)?(?:dis[\s-]?)?synergies)\b/.test(s) && !/after[\s-]?tax/.test(s)) {
    return "PRETAX_SYNERGIES";
  }
  if (/\b((?:pre[\s-]?tax\s+)?incremental\s+interest(?:\s+expense)?|new\s+acquisition\s+debt\s+interest)\b/.test(s)) return "INCREMENTAL_INTEREST";
  if (/\b((?:pre[\s-]?tax\s+)?foregone\s+interest(?:\s+on\s+cash)?|lost\s+interest\s+income)\b/.test(s)) return "FOREGONE_INTEREST";
  if (/\b(pro\s*forma\s+(?:combined\s+)?net\s+income|combined\s+pro\s*forma\s+net\s+income)\b/.test(s)) return "PRO_FORMA_NI";

  if (/\b(acquirer\s+(?:standalone\s+)?eps|standalone\s+(?:acquirer\s+)?eps)\b/.test(s)) return "STANDALONE_EPS";
  if (/\b(pro\s*forma\s+(?:combined\s+)?eps|combined\s+eps)\b/.test(s)) return "PRO_FORMA_EPS";
  if (/\b(?:eps\s+)?accretion\s*\/?\s*\(?dilution\)?\s*(?:\(%\)|%|pct\b|percent\b)/.test(s)) {
    return "ACCRETION_PCT";
  }
  // RT24-11: Exclude `(bps)` from ACCRETION_DOLLARS so basis-point rows don't get audited as dollars!
  if (/\b(?:eps\s+)?accretion\s*\/?\s*\(?dilution\)?(?:\s*\(\$\)|\s+per\s+share\b)?/.test(s) && !/\bbps\b|basis\s+points/.test(s)) {
    return "ACCRETION_DOLLARS";
  }

  return null;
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
 * Execute the Crossfoot v3.4.0 Institutional M&A Purchase Price Allocation (ASC 805 PPA / Goodwill & DTL),
 * Sources & Uses & EPS Accretion/Dilution Audit Engine (Round 24 Hardened).
 */
export function runMergerModelAudit(
  input: {
    xlsxModel?: XlsxWorkbookModel;
    pdfModel?: PdfExtractionResult;
  },
  opts?: MergerAuditOptions,
): MergerAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "merger_model";
  const warnings: string[] = [];
  const checks: MergerAuditCheck[] = [];
  let seq = 1;
  const pushCheck = (c: Omit<MergerAuditCheck, "id">) => {
    checks.push({ id: `MNA-${seq++}`, ...c });
  };

  let customMat: number | undefined;
  if (opts?.materiality !== undefined) {
    if (typeof opts.materiality === "number" && Number.isFinite(opts.materiality) && opts.materiality >= 0) {
      customMat = opts.materiality;
    } else {
      warnings.push(`Ignoring invalid materiality (${String(opts.materiality)}); using default tolerance.`);
    }
  }
  let customPerShareMat: number | undefined;
  if (opts?.perShareMateriality !== undefined) {
    if (typeof opts.perShareMateriality === "number" && Number.isFinite(opts.perShareMateriality) && opts.perShareMateriality >= 0) {
      customPerShareMat = opts.perShareMateriality;
    }
  }

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: {},
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No Excel workbook loaded for M&A PPA / Accretion-Dilution audit."],
    };
  }

  const orderedSheets = [...wb.sheets].sort((a, b) => {
    const ah = SHEET_MERGER_HINT_RE.test(a.name) ? 0 : 1;
    const bh = SHEET_MERGER_HINT_RE.test(b.name) ? 0 : 1;
    return ah - bh;
  });

  interface ParsedMergerSheet {
    sheetName: string;
    currency: string;
    scaleMult: number;
    bannerText: string;
    rawShareCounts: boolean;
    detectedDealStructure: "STOCK" | "ASSET";
    fields: Partial<Record<MergerFieldKey, ExtractedMergerCell>>;
    erroredKeys: Set<MergerFieldKey>;
    errorChecks: Array<Omit<MergerAuditCheck, "id">>;
  }

  const parsedSheets: ParsedMergerSheet[] = [];

  for (const sheet of orderedSheets) {
    const rowGrid = buildRowGrid(sheet);
    const sortedRows = [...rowGrid.keys()].sort((a, b) => a - b);
    if (sortedRows.length === 0) continue;

    let bannerText = sheet.name + " ";
    let fullTextForHints = sheet.name + " ";
    for (const r of sortedRows) {
      for (const cell of rowGrid.get(r)!.values()) {
        const s = typeof cell.evaluatedValue === "string" ? cell.evaluatedValue : typeof cell.cachedValue === "string" ? cell.cachedValue : "";
        if (!s) continue;
        if (r <= (sortedRows[Math.min(9, sortedRows.length - 1)] ?? 10)) bannerText += " " + s;
        fullTextForHints += " " + s;
      }
    }
    const scaleMult = detectSheetScaleMultiplier(bannerText);
    const currency = detectSheetCurrency(bannerText);
    const rawShareCounts = RAW_SHARE_BANNER_RE.test(bannerText);
    const detectedDealStructure: "STOCK" | "ASSET" = opts?.dealStructure ?? (ASSET_DEAL_HINT_RE.test(fullTextForHints) ? "ASSET" : "STOCK");

    const fields: Partial<Record<MergerFieldKey, ExtractedMergerCell>> = {};
    const erroredKeys = new Set<MergerFieldKey>();
    const errorChecks: Array<Omit<MergerAuditCheck, "id">> = [];
    const seenErrorAddrs = new Set<string>();

    for (const r of sortedRows) {
      const rm = rowGrid.get(r)!;
      const colsSorted = [...rm.entries()].sort((a, b) => a[0] - b[0]);
      for (let i = 0; i < colsSorted.length; i++) {
        const [cIdx, cell] = colsSorted[i]!;
        const txt =
          typeof cell.evaluatedValue === "string"
            ? cell.evaluatedValue
            : typeof cell.cachedValue === "string"
              ? cell.cachedValue
              : "";
        if (!txt.trim()) continue;
        const key = classifyMergerRow(txt);
        if (!key) continue;

        let valCell: NonNullable<ReturnType<typeof sheet.cells.get>> | undefined;
        // RT24-12: Scan all columns to the right of this label (until next recognized label) so errors in Year 2/3 columns are ALWAYS caught!
        for (let j = i + 1; j < colsSorted.length; j++) {
          const [nextCol, nextCell] = colsSorted[j]!;
          const nextTxt =
            typeof nextCell.evaluatedValue === "string"
              ? nextCell.evaluatedValue
              : typeof nextCell.cachedValue === "string"
                ? nextCell.cachedValue
                : "";
          if (nextTxt.trim() && classifyMergerRow(nextTxt)) break;

          const nextErr =
            nextCell.staleCheckStatus === "EVAL_ERROR" || nextCell.rawType === "error"
              ? (typeof nextCell.evaluatedValue === "string"
                  ? nextCell.evaluatedValue
                  : typeof nextCell.cachedValue === "string"
                    ? nextCell.cachedValue
                    : "#ERROR!")
              : isErrorVal(nextCell.evaluatedValue) ?? isErrorVal(nextCell.cachedValue);

          if (nextErr) {
            if (!seenErrorAddrs.has(nextCell.address)) {
              seenErrorAddrs.add(nextCell.address);
              erroredKeys.add(key);
              errorChecks.push({
                kind: "MERGER_EVAL_ERROR",
                sheet: sheet.name,
                title: `Formula Error on ${normLabel(txt)}`,
                status: "FAIL",
                severity: "RED",
                detail: `Cell ${sheet.name}!${nextCell.address} evaluated to ${nextErr}; dependent M&A PPA/accretion checks halted.`,
                refs: [{ sheet: sheet.name, address: nextCell.address, label: normLabel(txt) }],
              });
            }
            continue;
          }

          if (!valCell && nextCol - cIdx <= 4) {
            const num =
              typeof nextCell.evaluatedValue === "number"
                ? nextCell.evaluatedValue
                : typeof nextCell.cachedValue === "number"
                  ? nextCell.cachedValue
                  : undefined;
            if (num !== undefined && Number.isFinite(num)) {
              valCell = nextCell;
            }
          }
        }
        if (!valCell) continue;

        const ref: MergerCellRef = { sheet: sheet.name, address: valCell.address, label: normLabel(txt) };
        const rawNum =
          typeof valCell.evaluatedValue === "number"
            ? valCell.evaluatedValue
            : typeof valCell.cachedValue === "number"
              ? valCell.cachedValue
              : undefined;
        if (rawNum === undefined || !Number.isFinite(rawNum)) continue;

        let val: number;
        if (PERCENT_KEYS.has(key)) {
          val = normalizeRateDecimal(rawNum, valCell.isPercentFmt ? "%" : valCell.numFmt, txt);
        } else if (PER_SHARE_OR_RATIO_KEYS.has(key)) {
          val = rawNum;
        } else if (SHARE_COUNT_KEYS.has(key)) {
          val = rawShareCounts ? rawNum : rawNum * scaleMult;
        } else {
          val = rawNum * scaleMult;
        }

        if (!fields[key]) {
          fields[key] = { value: val, rawNumber: rawNum, ref };
        }
      }
    }

    // RT24-07: Auto-detect unscaled raw share counts on `$ in millions` sheets if unscaled shares match Offer*Shares or NI/Shares 100x closer!
    if (scaleMult > 1 && !rawShareCounts) {
      let unscaledBetter = false;
      if (fields.OFFER_PRICE && fields.TARGET_SHARES && fields.PURCHASE_EQUITY_VALUE && fields.PURCHASE_EQUITY_VALUE.value > 0) {
        const scaledErr = Math.abs(fields.OFFER_PRICE.value * fields.TARGET_SHARES.value - fields.PURCHASE_EQUITY_VALUE.value);
        const rawErr = Math.abs(fields.OFFER_PRICE.value * fields.TARGET_SHARES.rawNumber - fields.PURCHASE_EQUITY_VALUE.value);
        if (rawErr * 100 < scaledErr) unscaledBetter = true;
      } else if (fields.ACQUIRER_NI && fields.ACQUIRER_SHARES && fields.STANDALONE_EPS && Math.abs(fields.STANDALONE_EPS.value) > 0.01) {
        const scaledErr = Math.abs(fields.ACQUIRER_NI.value / fields.ACQUIRER_SHARES.value - fields.STANDALONE_EPS.value);
        const rawErr = Math.abs(fields.ACQUIRER_NI.value / fields.ACQUIRER_SHARES.rawNumber - fields.STANDALONE_EPS.value);
        if (rawErr * 100 < scaledErr) unscaledBetter = true;
      }
      if (unscaledBetter) {
        for (const sk of SHARE_COUNT_KEYS) {
          if (fields[sk]) fields[sk] = { ...fields[sk]!, value: fields[sk]!.rawNumber };
        }
      }
    }

    // RT24-11: Require genuine M&A/PPA/EPS evidence (NOT bare Total Sources/Uses on a non-M&A Liquidity sheet!)
    const keyCount = Object.keys(fields).length + erroredKeys.size;
    const hasDedicatedMergerKey = Boolean(
      fields.PURCHASE_EQUITY_VALUE ||
        fields.NEW_GOODWILL ||
        fields.NEW_DTL ||
        fields.INTANGIBLE_WRITEUP ||
        fields.PPE_WRITEUP ||
        fields.EXCHANGE_RATIO ||
        fields.PRO_FORMA_EPS ||
        fields.ACCRETION_DOLLARS ||
        fields.ACCRETION_PCT ||
        fields.CASH_CONSIDERATION ||
        fields.STOCK_CONSIDERATION,
    );
    const hasMergerSheetAndSu = SHEET_MERGER_HINT_RE.test(sheet.name) && Boolean(fields.TOTAL_SOURCES || fields.TOTAL_USES || erroredKeys.size > 0);
    if ((hasDedicatedMergerKey && keyCount >= 2) || hasMergerSheetAndSu) {
      parsedSheets.push({
        sheetName: sheet.name,
        currency,
        scaleMult,
        bannerText,
        rawShareCounts,
        detectedDealStructure,
        fields,
        erroredKeys,
        errorChecks,
      });
    }
  }

  if (parsedSheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency: "USD",
      overallStatus: "INCOMPLETE",
      metrics: {},
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: ["No M&A Sources & Uses, ASC 805 Purchase Price Allocation (PPA), or EPS Accretion/Dilution schedule detected."],
    };
  }

  parsedSheets.sort((a, b) => {
    const aScore = Object.keys(a.fields).length + a.erroredKeys.size + (SHEET_MERGER_HINT_RE.test(a.sheetName) ? 4 : 0);
    const bScore = Object.keys(b.fields).length + b.erroredKeys.size + (SHEET_MERGER_HINT_RE.test(b.sheetName) ? 4 : 0);
    return bScore - aScore;
  });

  const primary = parsedSheets[0]!;
  const cur = primary.currency;
  const f = primary.fields;
  const errs = primary.erroredKeys;
  const dealStructure = primary.detectedDealStructure;

  for (const ec of primary.errorChecks) pushCheck(ec);

  const moneyTol = (scaleVal: number) =>
    customMat !== undefined ? Math.max(customMat, 1e-6) : Math.max(1.0, Math.abs(scaleVal) * 0.0005);
  // RT24-04: Decouple per-share EPS tolerance strictly from aggregate dollar materiality!
  const perShareTol = () => (customPerShareMat !== undefined ? Math.max(customPerShareMat, 1e-4) : 0.015);
  const pctTol = () => 0.0025;

  const hasErr = (...keys: MergerFieldKey[]) => keys.some((k) => errs.has(k));

  // 1. Sources & Uses Balance Proof
  if (f.TOTAL_SOURCES && f.TOTAL_USES && !hasErr("TOTAL_SOURCES", "TOTAL_USES")) {
    const diff = f.TOTAL_SOURCES.value - f.TOTAL_USES.value;
    const tol = moneyTol(Math.max(Math.abs(f.TOTAL_SOURCES.value), Math.abs(f.TOTAL_USES.value)));
    if (Math.abs(diff) <= tol) {
      pushCheck({
        kind: "SOURCES_USES_BALANCE",
        sheet: primary.sheetName,
        title: "Sources & Uses Balance Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: f.TOTAL_USES.value,
        actualValue: f.TOTAL_SOURCES.value,
        formattedExpected: formatMoneyShort(f.TOTAL_USES.value, cur),
        formattedActual: formatMoneyShort(f.TOTAL_SOURCES.value, cur),
        detail: `Total Sources (${formatMoneyShort(f.TOTAL_SOURCES.value, cur)}) ties exactly to Total Uses (${formatMoneyShort(f.TOTAL_USES.value, cur)}).`,
        refs: [f.TOTAL_SOURCES.ref, f.TOTAL_USES.ref],
      });
    } else {
      pushCheck({
        kind: "SOURCES_USES_BALANCE",
        sheet: primary.sheetName,
        title: "Sources & Uses Balance Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: f.TOTAL_USES.value,
        actualValue: f.TOTAL_SOURCES.value,
        formattedExpected: formatMoneyShort(f.TOTAL_USES.value, cur),
        formattedActual: formatMoneyShort(f.TOTAL_SOURCES.value, cur),
        detail: `Sources & Uses OUT OF BALANCE by ${formatMoneyShort(diff, cur)}: Total Sources (${formatMoneyShort(f.TOTAL_SOURCES.value, cur)}) != Total Uses (${formatMoneyShort(f.TOTAL_USES.value, cur)}).`,
        refs: [f.TOTAL_SOURCES.ref, f.TOTAL_USES.ref],
      });
    }
  }

  // 2a. Offer Price * Target Shares === Purchase Equity Value
  if (f.OFFER_PRICE && f.TARGET_SHARES && f.PURCHASE_EQUITY_VALUE && !hasErr("OFFER_PRICE", "TARGET_SHARES", "PURCHASE_EQUITY_VALUE")) {
    const impliedEq = f.OFFER_PRICE.value * f.TARGET_SHARES.value;
    const diff = f.PURCHASE_EQUITY_VALUE.value - impliedEq;
    const tol = moneyTol(Math.max(Math.abs(impliedEq), Math.abs(f.PURCHASE_EQUITY_VALUE.value)));
    if (Math.abs(diff) <= tol) {
      pushCheck({
        kind: "PURCHASE_PRICE_MIX",
        sheet: primary.sheetName,
        title: "Implied Equity Purchase Price Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: impliedEq,
        actualValue: f.PURCHASE_EQUITY_VALUE.value,
        formattedExpected: formatMoneyShort(impliedEq, cur),
        formattedActual: formatMoneyShort(f.PURCHASE_EQUITY_VALUE.value, cur),
        detail: `Offer Price (${formatPerShare(f.OFFER_PRICE.value, cur)}) × Target Diluted Shares (${Math.round(f.TARGET_SHARES.value).toLocaleString("en-US")}) = ${formatMoneyShort(impliedEq, cur)} ties to Purchase Equity Value.`,
        refs: [f.OFFER_PRICE.ref, f.TARGET_SHARES.ref, f.PURCHASE_EQUITY_VALUE.ref],
      });
    } else {
      pushCheck({
        kind: "PURCHASE_PRICE_MIX",
        sheet: primary.sheetName,
        title: "Implied Equity Purchase Price Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: impliedEq,
        actualValue: f.PURCHASE_EQUITY_VALUE.value,
        formattedExpected: formatMoneyShort(impliedEq, cur),
        formattedActual: formatMoneyShort(f.PURCHASE_EQUITY_VALUE.value, cur),
        detail: `Purchase Equity Value (${formatMoneyShort(f.PURCHASE_EQUITY_VALUE.value, cur)}) diverges from Offer Price × Target Shares (${formatMoneyShort(impliedEq, cur)}) by ${formatMoneyShort(diff, cur)}.`,
        refs: [f.OFFER_PRICE.ref, f.TARGET_SHARES.ref, f.PURCHASE_EQUITY_VALUE.ref],
      });
    }
  }

  // 2b. Cash + Stock (+ Rollover) === Purchase Equity Value (RT24-10: only assert full sum when >=2 components OR implied 100% mix!)
  const consPartsCount = (f.CASH_CONSIDERATION ? 1 : 0) + (f.STOCK_CONSIDERATION ? 1 : 0) + (f.ROLLOVER_EQUITY ? 1 : 0);
  const singleIsAllDeal =
    (f.CASH_CONSIDERATION && (!f.CASH_MIX_PCT || Math.abs(f.CASH_MIX_PCT.value - 1) <= pctTol()) && !f.STOCK_MIX_PCT) ||
    (f.STOCK_CONSIDERATION && (!f.STOCK_MIX_PCT || Math.abs(f.STOCK_MIX_PCT.value - 1) <= pctTol()) && !f.CASH_MIX_PCT);
  if (
    f.PURCHASE_EQUITY_VALUE &&
    (consPartsCount >= 2 || (consPartsCount === 1 && singleIsAllDeal)) &&
    !hasErr("PURCHASE_EQUITY_VALUE", "CASH_CONSIDERATION", "STOCK_CONSIDERATION", "ROLLOVER_EQUITY")
  ) {
    const sumCons = (f.CASH_CONSIDERATION?.value ?? 0) + (f.STOCK_CONSIDERATION?.value ?? 0) + (f.ROLLOVER_EQUITY?.value ?? 0);
    const diff = f.PURCHASE_EQUITY_VALUE.value - sumCons;
    const tol = moneyTol(Math.max(Math.abs(sumCons), Math.abs(f.PURCHASE_EQUITY_VALUE.value)));
    const refs = [f.CASH_CONSIDERATION?.ref, f.STOCK_CONSIDERATION?.ref, f.ROLLOVER_EQUITY?.ref, f.PURCHASE_EQUITY_VALUE.ref].filter(
      (x): x is MergerCellRef => Boolean(x),
    );
    if (Math.abs(diff) <= tol) {
      pushCheck({
        kind: "PURCHASE_PRICE_MIX",
        sheet: primary.sheetName,
        title: "Consideration Mix Reconciliation",
        status: "PASS",
        severity: "GREEN",
        expectedValue: f.PURCHASE_EQUITY_VALUE.value,
        actualValue: sumCons,
        formattedExpected: formatMoneyShort(f.PURCHASE_EQUITY_VALUE.value, cur),
        formattedActual: formatMoneyShort(sumCons, cur),
        detail: `Cash + Stock${f.ROLLOVER_EQUITY ? " + Rollover" : ""} Consideration (${formatMoneyShort(sumCons, cur)}) ties to Purchase Equity Value.`,
        refs,
      });
    } else if (consPartsCount >= 2) {
      pushCheck({
        kind: "PURCHASE_PRICE_MIX",
        sheet: primary.sheetName,
        title: "Consideration Mix Reconciliation",
        status: "FAIL",
        severity: "RED",
        expectedValue: f.PURCHASE_EQUITY_VALUE.value,
        actualValue: sumCons,
        formattedExpected: formatMoneyShort(f.PURCHASE_EQUITY_VALUE.value, cur),
        formattedActual: formatMoneyShort(sumCons, cur),
        detail: `Consideration components (${formatMoneyShort(sumCons, cur)}) disagree with Purchase Equity Value (${formatMoneyShort(f.PURCHASE_EQUITY_VALUE.value, cur)}) by ${formatMoneyShort(diff, cur)}.`,
        refs,
      });
    }
  }

  // 2c. Cash % + Stock % (+ Rollover %) === 100% (RT24-10!)
  if (f.CASH_MIX_PCT && f.STOCK_MIX_PCT && !hasErr("CASH_MIX_PCT", "STOCK_MIX_PCT", "ROLLOVER_MIX_PCT", "ROLLOVER_EQUITY")) {
    const rolloverPct =
      f.ROLLOVER_MIX_PCT?.value ??
      (f.ROLLOVER_EQUITY && f.PURCHASE_EQUITY_VALUE && f.PURCHASE_EQUITY_VALUE.value > 0
        ? f.ROLLOVER_EQUITY.value / f.PURCHASE_EQUITY_VALUE.value
        : 0);
    const sumPct = f.CASH_MIX_PCT.value + f.STOCK_MIX_PCT.value + rolloverPct;
    const refs = [f.CASH_MIX_PCT.ref, f.STOCK_MIX_PCT.ref, f.ROLLOVER_MIX_PCT?.ref, f.ROLLOVER_EQUITY?.ref].filter(
      (x): x is MergerCellRef => Boolean(x),
    );
    if (Math.abs(sumPct - 1.0) <= pctTol()) {
      pushCheck({
        kind: "PURCHASE_PRICE_MIX",
        sheet: primary.sheetName,
        title: "Consideration Mix % === 100%",
        status: "PASS",
        severity: "GREEN",
        expectedValue: 1.0,
        actualValue: sumPct,
        formattedExpected: "100.00%",
        formattedActual: formatPct(sumPct),
        detail: `Cash (${formatPct(f.CASH_MIX_PCT.value)}) + Stock (${formatPct(f.STOCK_MIX_PCT.value)})${
          rolloverPct > 0 ? ` + Rollover (${formatPct(rolloverPct)})` : ""
        } = ${formatPct(sumPct)}.`,
        refs,
      });
    } else {
      pushCheck({
        kind: "PURCHASE_PRICE_MIX",
        sheet: primary.sheetName,
        title: "Consideration Mix % === 100%",
        status: "FAIL",
        severity: "RED",
        expectedValue: 1.0,
        actualValue: sumPct,
        formattedExpected: "100.00%",
        formattedActual: formatPct(sumPct),
        detail: `Cash (${formatPct(f.CASH_MIX_PCT.value)}) + Stock (${formatPct(f.STOCK_MIX_PCT.value)})${
          rolloverPct > 0 ? ` + Rollover (${formatPct(rolloverPct)})` : ""
        } = ${formatPct(sumPct)} != 100.00%.`,
        refs,
      });
    }
  }

  // 3. ASC 805-740 Deferred Tax Liability (DTL) / DTA Creation Proof (RT24-05 Asset Deal & RT24-06 Signed DTA!)
  const totalWriteUp = (f.INTANGIBLE_WRITEUP?.value ?? 0) + (f.PPE_WRITEUP?.value ?? 0);
  if ((f.INTANGIBLE_WRITEUP || f.PPE_WRITEUP) && f.TAX_RATE && f.NEW_DTL && !hasErr("INTANGIBLE_WRITEUP", "PPE_WRITEUP", "TAX_RATE", "NEW_DTL")) {
    const expectedDtl = dealStructure === "ASSET" ? 0 : totalWriteUp * f.TAX_RATE.value;
    const actualDtl = f.NEW_DTL.value;
    const diff = actualDtl - expectedDtl;
    const tol = moneyTol(Math.max(Math.abs(expectedDtl), Math.abs(actualDtl), Math.abs(totalWriteUp)));
    const refs = [f.INTANGIBLE_WRITEUP?.ref, f.PPE_WRITEUP?.ref, f.TAX_RATE.ref, f.NEW_DTL.ref].filter(
      (x): x is MergerCellRef => Boolean(x),
    );
    if (Math.abs(diff) <= tol) {
      pushCheck({
        kind: "ASC805_DTL_CREATION",
        sheet: primary.sheetName,
        title:
          dealStructure === "ASSET"
            ? "ASC 805 Asset Deal / §338(h)(10) Zero-DTL Proof"
            : "ASC 805-740 Deferred Tax Liability (DTL) Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: expectedDtl,
        actualValue: actualDtl,
        formattedExpected: formatMoneyShort(expectedDtl, cur),
        formattedActual: formatMoneyShort(actualDtl, cur),
        detail:
          dealStructure === "ASSET"
            ? `Asset purchase / §338(h)(10) tax-deductible step-up: New DTL = ${formatMoneyShort(actualDtl, cur)} (expected $0).`
            : `Net Write-Up (${formatMoneyShort(totalWriteUp, cur)}) × Tax Rate (${formatPct(f.TAX_RATE.value)}) = ${formatMoneyShort(expectedDtl, cur)} ties to New DTL/DTA Created.`,
        refs,
      });
    } else {
      pushCheck({
        kind: "ASC805_DTL_CREATION",
        sheet: primary.sheetName,
        title: "ASC 805-740 Deferred Tax Liability (DTL) Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: expectedDtl,
        actualValue: actualDtl,
        formattedExpected: formatMoneyShort(expectedDtl, cur),
        formattedActual: formatMoneyShort(actualDtl, cur),
        detail:
          dealStructure === "ASSET"
            ? `Asset deal / §338(h)(10) expects $0 New DTL on tax-deductible write-ups, but reported ${formatMoneyShort(actualDtl, cur)}.`
            : `New DTL/DTA (${formatMoneyShort(actualDtl, cur)}) disagrees with ASC 805-740 expected (Net Write-Up ${formatMoneyShort(totalWriteUp, cur)} × ${formatPct(f.TAX_RATE.value)} = ${formatMoneyShort(expectedDtl, cur)}) by ${formatMoneyShort(diff, cur)}.`,
        refs,
      });
    }
  }

  // 4. ASC 805 Goodwill Creation Proof (RT24-05 Asset Deal & RT24-06 Signed DTL!)
  if (
    f.PURCHASE_EQUITY_VALUE &&
    f.TARGET_BOOK_EQUITY &&
    f.NEW_GOODWILL &&
    !hasErr("PURCHASE_EQUITY_VALUE", "TARGET_BOOK_EQUITY", "EXISTING_GOODWILL", "INTANGIBLE_WRITEUP", "PPE_WRITEUP", "NEW_DTL", "NEW_GOODWILL")
  ) {
    const existingGw = Math.abs(f.EXISTING_GOODWILL?.value ?? 0);
    const intangWu = f.INTANGIBLE_WRITEUP?.value ?? 0;
    const ppeWu = f.PPE_WRITEUP?.value ?? 0;
    const dtlExplicit = f.NEW_DTL !== undefined;
    const dtl = dtlExplicit
      ? f.NEW_DTL!.value
      : dealStructure === "ASSET"
        ? 0
        : f.TAX_RATE && Math.abs(totalWriteUp) > 0
          ? totalWriteUp * f.TAX_RATE.value
          : 0;
    const expectedGw = f.PURCHASE_EQUITY_VALUE.value - f.TARGET_BOOK_EQUITY.value + existingGw - intangWu - ppeWu + dtl;
    const actualGw = f.NEW_GOODWILL.value;
    const diff = actualGw - expectedGw;
    const tol = moneyTol(Math.max(Math.abs(expectedGw), Math.abs(actualGw), Math.abs(f.PURCHASE_EQUITY_VALUE.value)));
    const refs = [
      f.PURCHASE_EQUITY_VALUE.ref,
      f.TARGET_BOOK_EQUITY.ref,
      f.EXISTING_GOODWILL?.ref,
      f.INTANGIBLE_WRITEUP?.ref,
      f.PPE_WRITEUP?.ref,
      f.NEW_DTL?.ref,
      f.NEW_GOODWILL.ref,
    ].filter((x): x is MergerCellRef => Boolean(x));

    if (Math.abs(diff) <= tol) {
      if (actualGw < -tol) {
        pushCheck({
          kind: "ASC805_GOODWILL_PROOF",
          sheet: primary.sheetName,
          title: "ASC 805 Goodwill Creation (Bargain Purchase Review)",
          status: "WARNING",
          severity: "AMBER",
          expectedValue: expectedGw,
          actualValue: actualGw,
          formattedExpected: formatMoneyShort(expectedGw, cur),
          formattedActual: formatMoneyShort(actualGw, cur),
          detail: `Goodwill ties mathematically (${formatMoneyShort(actualGw, cur)}) but is NEGATIVE — verify ASC 805-30-25-2 Bargain Purchase Gain treatment instead of negative goodwill asset.`,
          refs,
        });
      } else {
        pushCheck({
          kind: "ASC805_GOODWILL_PROOF",
          sheet: primary.sheetName,
          title: "ASC 805 Goodwill Creation Proof",
          status: "PASS",
          severity: "GREEN",
          expectedValue: expectedGw,
          actualValue: actualGw,
          formattedExpected: formatMoneyShort(expectedGw, cur),
          formattedActual: formatMoneyShort(actualGw, cur),
          detail: `Purchase Equity (${formatMoneyShort(f.PURCHASE_EQUITY_VALUE.value, cur)}) - Book Equity (${formatMoneyShort(f.TARGET_BOOK_EQUITY.value, cur)}) + Existing GW (${formatMoneyShort(existingGw, cur)}) - Write-Ups (${formatMoneyShort(intangWu + ppeWu, cur)}) + New DTL (${formatMoneyShort(dtl, cur)}) = ${formatMoneyShort(expectedGw, cur)}.`,
          refs,
        });
      }
    } else {
      const gwWithoutDtl = expectedGw - dtl;
      const missingDtl = Math.abs(dtl) > tol && Math.abs(actualGw - gwWithoutDtl) <= tol;
      // RT24-05: If NEW_DTL row was omitted on an unspecified-structure deal, emit WARNING asking to confirm Asset/§338(h)(10) vs Stock deal!
      if (missingDtl && !dtlExplicit && !opts?.dealStructure) {
        pushCheck({
          kind: "ASC805_GOODWILL_PROOF",
          sheet: primary.sheetName,
          title: "ASC 805 Goodwill Creation (Confirm Stock vs Asset / §338(h)(10) DTL)",
          status: "WARNING",
          severity: "AMBER",
          expectedValue: expectedGw,
          actualValue: actualGw,
          formattedExpected: formatMoneyShort(expectedGw, cur),
          formattedActual: formatMoneyShort(actualGw, cur),
          detail: `Reported Goodwill (${formatMoneyShort(actualGw, cur)}) excludes ASC 805-740 DTL (${formatMoneyShort(dtl, cur)}). Valid ONLY for an Asset Purchase / §338(h)(10) tax-deductible step-up; in a Stock Deal, Goodwill is understated by ${formatMoneyShort(dtl, cur)}!`,
          refs,
        });
      } else {
        pushCheck({
          kind: "ASC805_GOODWILL_PROOF",
          sheet: primary.sheetName,
          title: "ASC 805 Goodwill Creation Proof",
          status: "FAIL",
          severity: "RED",
          expectedValue: expectedGw,
          actualValue: actualGw,
          formattedExpected: formatMoneyShort(expectedGw, cur),
          formattedActual: formatMoneyShort(actualGw, cur),
          detail: missingDtl
            ? `MISSING DTL IN GOODWILL (ASC 805-740 BREAK): Reported Goodwill (${formatMoneyShort(actualGw, cur)}) omitted ${formatMoneyShort(dtl, cur)} New DTL created on asset write-ups (expected ${formatMoneyShort(expectedGw, cur)})!`
            : `New Goodwill (${formatMoneyShort(actualGw, cur)}) diverges from ASC 805 PPA identity (${formatMoneyShort(expectedGw, cur)}) by ${formatMoneyShort(diff, cur)}.`,
          refs,
        });
      }
    }
  }

  // 5a. Exchange Ratio Proof (RT24-08: accept BOTH headline Offer/Acquirer AND partial-stock blended Stock%*Offer/Acquirer!)
  if (f.EXCHANGE_RATIO && f.OFFER_PRICE && f.ACQUIRER_SHARE_PRICE && f.ACQUIRER_SHARE_PRICE.value > 0 && !hasErr("EXCHANGE_RATIO", "OFFER_PRICE", "ACQUIRER_SHARE_PRICE")) {
    const headlineEx = f.OFFER_PRICE.value / f.ACQUIRER_SHARE_PRICE.value;
    const stockFrac =
      f.STOCK_MIX_PCT?.value ??
      (f.STOCK_CONSIDERATION && f.PURCHASE_EQUITY_VALUE && f.PURCHASE_EQUITY_VALUE.value > 0
        ? f.STOCK_CONSIDERATION.value / f.PURCHASE_EQUITY_VALUE.value
        : undefined);
    const blendedEx = stockFrac !== undefined && stockFrac > 0 && stockFrac < 0.999 ? headlineEx * stockFrac : undefined;
    const actEx = f.EXCHANGE_RATIO.value;
    const diffHead = Math.abs(actEx - headlineEx);
    const diffBlend = blendedEx !== undefined ? Math.abs(actEx - blendedEx) : Number.POSITIVE_INFINITY;
    const bestExp = diffBlend < diffHead ? blendedEx! : headlineEx;
    const bestDiff = Math.min(diffHead, diffBlend);
    const convLabel = diffBlend < diffHead ? `Blended (${formatPct(stockFrac!)} Stock × Offer / Acquirer)` : "Headline (Offer / Acquirer)";
    const tol = Math.max(0.002, Math.abs(bestExp) * 0.002);
    if (bestDiff <= tol) {
      pushCheck({
        kind: "EXCHANGE_RATIO_SHARES",
        sheet: primary.sheetName,
        title: "Stock Exchange Ratio Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: bestExp,
        actualValue: actEx,
        formattedExpected: `${bestExp.toFixed(4)}x`,
        formattedActual: `${actEx.toFixed(4)}x`,
        detail: `${convLabel} = ${bestExp.toFixed(4)}x ties to Exchange Ratio.`,
        refs: [f.OFFER_PRICE.ref, f.ACQUIRER_SHARE_PRICE.ref, f.EXCHANGE_RATIO.ref],
      });
    } else {
      pushCheck({
        kind: "EXCHANGE_RATIO_SHARES",
        sheet: primary.sheetName,
        title: "Stock Exchange Ratio Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: bestExp,
        actualValue: actEx,
        formattedExpected: `${bestExp.toFixed(4)}x`,
        formattedActual: `${actEx.toFixed(4)}x`,
        detail: `Exchange Ratio (${actEx.toFixed(4)}x) disagrees with Headline (${headlineEx.toFixed(4)}x)${
          blendedEx !== undefined ? ` and Blended (${blendedEx.toFixed(4)}x)` : ""
        }.`,
        refs: [f.OFFER_PRICE.ref, f.ACQUIRER_SHARE_PRICE.ref, f.EXCHANGE_RATIO.ref],
      });
    }
  }

  // 5b. New Acquirer Shares Issued Proof (Stock Consideration / Acquirer Share Price)
  if (f.STOCK_CONSIDERATION && f.ACQUIRER_SHARE_PRICE && f.ACQUIRER_SHARE_PRICE.value > 0 && f.NEW_SHARES_ISSUED && !hasErr("STOCK_CONSIDERATION", "ACQUIRER_SHARE_PRICE", "NEW_SHARES_ISSUED")) {
    const expNewSh = f.STOCK_CONSIDERATION.value / f.ACQUIRER_SHARE_PRICE.value;
    const actNewSh = f.NEW_SHARES_ISSUED.value;
    const diff = actNewSh - expNewSh;
    const tol = moneyTol(Math.max(Math.abs(expNewSh), Math.abs(actNewSh)));
    if (Math.abs(diff) <= tol) {
      pushCheck({
        kind: "EXCHANGE_RATIO_SHARES",
        sheet: primary.sheetName,
        title: "New Acquirer Shares Issued Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: expNewSh,
        actualValue: actNewSh,
        formattedExpected: Math.round(expNewSh).toLocaleString("en-US"),
        formattedActual: Math.round(actNewSh).toLocaleString("en-US"),
        detail: `Stock Consideration (${formatMoneyShort(f.STOCK_CONSIDERATION.value, cur)}) / Acquirer Share Price (${formatPerShare(f.ACQUIRER_SHARE_PRICE.value, cur)}) = ${Math.round(expNewSh).toLocaleString("en-US")} shares.`,
        refs: [f.STOCK_CONSIDERATION.ref, f.ACQUIRER_SHARE_PRICE.ref, f.NEW_SHARES_ISSUED.ref],
      });
    } else {
      pushCheck({
        kind: "EXCHANGE_RATIO_SHARES",
        sheet: primary.sheetName,
        title: "New Acquirer Shares Issued Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: expNewSh,
        actualValue: actNewSh,
        formattedExpected: Math.round(expNewSh).toLocaleString("en-US"),
        formattedActual: Math.round(actNewSh).toLocaleString("en-US"),
        detail: `New Acquirer Shares Issued (${Math.round(actNewSh).toLocaleString("en-US")}) disagrees with Stock Consideration / Acquirer Share Price (${Math.round(expNewSh).toLocaleString("en-US")}).`,
        refs: [f.STOCK_CONSIDERATION.ref, f.ACQUIRER_SHARE_PRICE.ref, f.NEW_SHARES_ISSUED.ref],
      });
    }
  }

  // 5c. Pro Forma Diluted Shares === Acquirer Standalone Shares + New Shares Issued
  if (f.ACQUIRER_SHARES && f.NEW_SHARES_ISSUED && f.PRO_FORMA_SHARES && !hasErr("ACQUIRER_SHARES", "NEW_SHARES_ISSUED", "PRO_FORMA_SHARES")) {
    const expPfSh = f.ACQUIRER_SHARES.value + f.NEW_SHARES_ISSUED.value;
    const actPfSh = f.PRO_FORMA_SHARES.value;
    const diff = actPfSh - expPfSh;
    const tol = moneyTol(Math.max(Math.abs(expPfSh), Math.abs(actPfSh)));
    if (Math.abs(diff) <= tol) {
      pushCheck({
        kind: "EXCHANGE_RATIO_SHARES",
        sheet: primary.sheetName,
        title: "Pro Forma Diluted Share Count Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: expPfSh,
        actualValue: actPfSh,
        formattedExpected: Math.round(expPfSh).toLocaleString("en-US"),
        formattedActual: Math.round(actPfSh).toLocaleString("en-US"),
        detail: `Acquirer Standalone Shares (${Math.round(f.ACQUIRER_SHARES.value).toLocaleString("en-US")}) + New Shares Issued (${Math.round(f.NEW_SHARES_ISSUED.value).toLocaleString("en-US")}) = ${Math.round(expPfSh).toLocaleString("en-US")}.`,
        refs: [f.ACQUIRER_SHARES.ref, f.NEW_SHARES_ISSUED.ref, f.PRO_FORMA_SHARES.ref],
      });
    } else {
      pushCheck({
        kind: "EXCHANGE_RATIO_SHARES",
        sheet: primary.sheetName,
        title: "Pro Forma Diluted Share Count Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: expPfSh,
        actualValue: actPfSh,
        formattedExpected: Math.round(expPfSh).toLocaleString("en-US"),
        formattedActual: Math.round(actPfSh).toLocaleString("en-US"),
        detail: `Pro Forma Shares (${Math.round(actPfSh).toLocaleString("en-US")}) disagrees with Acquirer + New Shares (${Math.round(expPfSh).toLocaleString("en-US")}) by ${Math.round(diff).toLocaleString("en-US")}.`,
        refs: [f.ACQUIRER_SHARES.ref, f.NEW_SHARES_ISSUED.ref, f.PRO_FORMA_SHARES.ref],
      });
    }
  }

  // 6. Pro Forma Combined Net Income Bridge Proof (RT24-09: signed Pre-Tax Synergies / Dis-Synergies!)
  if (
    f.ACQUIRER_NI &&
    f.TARGET_NI &&
    f.PRO_FORMA_NI &&
    !hasErr("ACQUIRER_NI", "TARGET_NI", "PRETAX_SYNERGIES", "INCREMENTAL_INTEREST", "FOREGONE_INTEREST", "INCREMENTAL_DA", "TAX_RATE", "PRO_FORMA_NI")
  ) {
    const taxRate = f.TAX_RATE?.value ?? 0;
    // RT24-09: Preserve signed synergies (negative = revenue/cost dis-synergy reduces NI!); expenses subtract magnitude!
    const syn = f.PRETAX_SYNERGIES?.value ?? 0;
    const incInt = Math.abs(f.INCREMENTAL_INTEREST?.value ?? 0);
    const forgInt = Math.abs(f.FOREGONE_INTEREST?.value ?? 0);
    const incDa = Math.abs(f.INCREMENTAL_DA?.value ?? 0);
    const preTaxAdj = syn - incInt - forgInt - incDa;
    const afterTaxAdj = preTaxAdj * (1 - taxRate);
    const expPfNi = f.ACQUIRER_NI.value + f.TARGET_NI.value + afterTaxAdj;
    const actPfNi = f.PRO_FORMA_NI.value;
    const diff = actPfNi - expPfNi;
    const tol = moneyTol(Math.max(Math.abs(expPfNi), Math.abs(actPfNi)));
    const refs = [
      f.ACQUIRER_NI.ref,
      f.TARGET_NI.ref,
      f.PRETAX_SYNERGIES?.ref,
      f.INCREMENTAL_INTEREST?.ref,
      f.FOREGONE_INTEREST?.ref,
      f.INCREMENTAL_DA?.ref,
      f.TAX_RATE?.ref,
      f.PRO_FORMA_NI.ref,
    ].filter((x): x is MergerCellRef => Boolean(x));

    if (Math.abs(diff) <= tol) {
      pushCheck({
        kind: "PRO_FORMA_NET_INCOME",
        sheet: primary.sheetName,
        title: "Pro Forma Net Income Bridge Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: expPfNi,
        actualValue: actPfNi,
        formattedExpected: formatMoneyShort(expPfNi, cur),
        formattedActual: formatMoneyShort(actPfNi, cur),
        detail: `Acquirer NI (${formatMoneyShort(f.ACQUIRER_NI.value, cur)}) + Target NI (${formatMoneyShort(f.TARGET_NI.value, cur)}) + After-Tax Deal Adjustments (${formatMoneyShort(afterTaxAdj, cur)}) = ${formatMoneyShort(expPfNi, cur)}.`,
        refs,
      });
    } else {
      const noTaxEffect = f.ACQUIRER_NI.value + f.TARGET_NI.value + preTaxAdj;
      const forgotTax = taxRate > 0 && Math.abs(preTaxAdj) > tol && Math.abs(actPfNi - noTaxEffect) <= tol;
      pushCheck({
        kind: "PRO_FORMA_NET_INCOME",
        sheet: primary.sheetName,
        title: "Pro Forma Net Income Bridge Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: expPfNi,
        actualValue: actPfNi,
        formattedExpected: formatMoneyShort(expPfNi, cur),
        formattedActual: formatMoneyShort(actPfNi, cur),
        detail: forgotTax
          ? `UNTAXED MERGER ADJUSTMENTS DETECTED: Pro Forma Net Income (${formatMoneyShort(actPfNi, cur)}) added pre-tax synergies/interest/D&A without applying (1 - ${formatPct(taxRate)}) tax shield (expected ${formatMoneyShort(expPfNi, cur)})!`
          : `Pro Forma Net Income (${formatMoneyShort(actPfNi, cur)}) disagrees with Combined Net Income Bridge (${formatMoneyShort(expPfNi, cur)}) by ${formatMoneyShort(diff, cur)}.`,
        refs,
      });
    }
  }

  // 7. Standalone EPS, Pro Forma EPS & Accretion / (Dilution) Tie-Outs
  if (f.ACQUIRER_NI && f.ACQUIRER_SHARES && f.ACQUIRER_SHARES.value > 0 && f.STANDALONE_EPS && !hasErr("ACQUIRER_NI", "ACQUIRER_SHARES", "STANDALONE_EPS")) {
    const expEps = f.ACQUIRER_NI.value / f.ACQUIRER_SHARES.value;
    const actEps = f.STANDALONE_EPS.value;
    if (Math.abs(actEps - expEps) <= perShareTol()) {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "Acquirer Standalone EPS Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: expEps,
        actualValue: actEps,
        formattedExpected: formatPerShare(expEps, cur),
        formattedActual: formatPerShare(actEps, cur),
        detail: `Acquirer NI / Acquirer Shares = ${formatPerShare(expEps, cur)} ties to Standalone EPS.`,
        refs: [f.ACQUIRER_NI.ref, f.ACQUIRER_SHARES.ref, f.STANDALONE_EPS.ref],
      });
    } else {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "Acquirer Standalone EPS Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: expEps,
        actualValue: actEps,
        formattedExpected: formatPerShare(expEps, cur),
        formattedActual: formatPerShare(actEps, cur),
        detail: `Standalone EPS (${formatPerShare(actEps, cur)}) disagrees with Acquirer NI / Shares (${formatPerShare(expEps, cur)}).`,
        refs: [f.ACQUIRER_NI.ref, f.ACQUIRER_SHARES.ref, f.STANDALONE_EPS.ref],
      });
    }
  }

  if (f.PRO_FORMA_NI && f.PRO_FORMA_SHARES && f.PRO_FORMA_SHARES.value > 0 && f.PRO_FORMA_EPS && !hasErr("PRO_FORMA_NI", "PRO_FORMA_SHARES", "PRO_FORMA_EPS")) {
    const expPfEps = f.PRO_FORMA_NI.value / f.PRO_FORMA_SHARES.value;
    const actPfEps = f.PRO_FORMA_EPS.value;
    if (Math.abs(actPfEps - expPfEps) <= perShareTol()) {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "Pro Forma Combined EPS Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: expPfEps,
        actualValue: actPfEps,
        formattedExpected: formatPerShare(expPfEps, cur),
        formattedActual: formatPerShare(actPfEps, cur),
        detail: `Pro Forma NI / Pro Forma Shares = ${formatPerShare(expPfEps, cur)} ties to Pro Forma EPS.`,
        refs: [f.PRO_FORMA_NI.ref, f.PRO_FORMA_SHARES.ref, f.PRO_FORMA_EPS.ref],
      });
    } else {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "Pro Forma Combined EPS Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: expPfEps,
        actualValue: actPfEps,
        formattedExpected: formatPerShare(expPfEps, cur),
        formattedActual: formatPerShare(actPfEps, cur),
        detail: `Pro Forma EPS (${formatPerShare(actPfEps, cur)}) disagrees with Pro Forma NI / Pro Forma Shares (${formatPerShare(expPfEps, cur)}).`,
        refs: [f.PRO_FORMA_NI.ref, f.PRO_FORMA_SHARES.ref, f.PRO_FORMA_EPS.ref],
      });
    }
  }

  const standEps = f.STANDALONE_EPS?.value ?? (f.ACQUIRER_NI && f.ACQUIRER_SHARES && f.ACQUIRER_SHARES.value > 0 ? f.ACQUIRER_NI.value / f.ACQUIRER_SHARES.value : undefined);
  const pfEps = f.PRO_FORMA_EPS?.value ?? (f.PRO_FORMA_NI && f.PRO_FORMA_SHARES && f.PRO_FORMA_SHARES.value > 0 ? f.PRO_FORMA_NI.value / f.PRO_FORMA_SHARES.value : undefined);
  const impliedAccrDollars = standEps !== undefined && pfEps !== undefined ? pfEps - standEps : undefined;
  const impliedAccrPct = impliedAccrDollars !== undefined && standEps !== undefined && Math.abs(standEps) > 1e-9 ? impliedAccrDollars / Math.abs(standEps) : undefined;

  if (f.ACCRETION_DOLLARS && impliedAccrDollars !== undefined && !hasErr("ACCRETION_DOLLARS", "STANDALONE_EPS", "PRO_FORMA_EPS")) {
    const actAccr = f.ACCRETION_DOLLARS.value;
    if (Math.abs(actAccr - impliedAccrDollars) <= perShareTol()) {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "EPS Accretion / (Dilution) ($) Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: impliedAccrDollars,
        actualValue: actAccr,
        formattedExpected: formatPerShare(impliedAccrDollars, cur),
        formattedActual: formatPerShare(actAccr, cur),
        detail: `Pro Forma EPS (${formatPerShare(pfEps!, cur)}) - Standalone EPS (${formatPerShare(standEps!, cur)}) = ${formatPerShare(impliedAccrDollars, cur)}.`,
        refs: [f.PRO_FORMA_EPS?.ref, f.STANDALONE_EPS?.ref, f.ACCRETION_DOLLARS.ref].filter((x): x is MergerCellRef => Boolean(x)),
      });
    } else {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "EPS Accretion / (Dilution) ($) Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: impliedAccrDollars,
        actualValue: actAccr,
        formattedExpected: formatPerShare(impliedAccrDollars, cur),
        formattedActual: formatPerShare(actAccr, cur),
        detail: `Reported Accretion/(Dilution) (${formatPerShare(actAccr, cur)}) disagrees with PF EPS - Standalone EPS (${formatPerShare(impliedAccrDollars, cur)}).`,
        refs: [f.PRO_FORMA_EPS?.ref, f.STANDALONE_EPS?.ref, f.ACCRETION_DOLLARS.ref].filter((x): x is MergerCellRef => Boolean(x)),
      });
    }
  }

  if (f.ACCRETION_PCT && impliedAccrPct !== undefined && !hasErr("ACCRETION_PCT", "STANDALONE_EPS", "PRO_FORMA_EPS")) {
    const actAccrPct = f.ACCRETION_PCT.value;
    if (Math.abs(actAccrPct - impliedAccrPct) <= pctTol()) {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "EPS Accretion / (Dilution) (%) Proof",
        status: "PASS",
        severity: "GREEN",
        expectedValue: impliedAccrPct,
        actualValue: actAccrPct,
        formattedExpected: formatPct(impliedAccrPct),
        formattedActual: formatPct(actAccrPct),
        detail: `Accretion/(Dilution) % (${formatPct(actAccrPct)}) ties to (PF EPS - Standalone EPS) / |Standalone EPS| (${formatPct(impliedAccrPct)}).`,
        refs: [f.PRO_FORMA_EPS?.ref, f.STANDALONE_EPS?.ref, f.ACCRETION_PCT.ref].filter((x): x is MergerCellRef => Boolean(x)),
      });
    } else {
      pushCheck({
        kind: "EPS_ACCRETION_DILUTION",
        sheet: primary.sheetName,
        title: "EPS Accretion / (Dilution) (%) Proof",
        status: "FAIL",
        severity: "RED",
        expectedValue: impliedAccrPct,
        actualValue: actAccrPct,
        formattedExpected: formatPct(impliedAccrPct),
        formattedActual: formatPct(actAccrPct),
        detail: `Reported Accretion/(Dilution) % (${formatPct(actAccrPct)}) disagrees with expected ${formatPct(impliedAccrPct)}.`,
        refs: [f.PRO_FORMA_EPS?.ref, f.STANDALONE_EPS?.ref, f.ACCRETION_PCT.ref].filter((x): x is MergerCellRef => Boolean(x)),
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: MergerAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const accrVal = f.ACCRETION_DOLLARS?.value ?? impliedAccrDollars;
  const verdictLabel: MergerSummaryMetrics["verdictLabel"] =
    accrVal === undefined ? undefined : accrVal > 0.005 ? "ACCRETIVE" : accrVal < -0.005 ? "DILUTIVE" : "BREAKEVEN";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    sheetEvaluated: primary.sheetName,
    currency: cur,
    overallStatus,
    metrics: {
      dealStructure,
      purchaseEquityValue: f.PURCHASE_EQUITY_VALUE?.value,
      totalSources: f.TOTAL_SOURCES?.value,
      totalUses: f.TOTAL_USES?.value,
      cashConsideration: f.CASH_CONSIDERATION?.value,
      stockConsideration: f.STOCK_CONSIDERATION?.value,
      newDtlCreated: f.NEW_DTL?.value,
      newGoodwillCreated: f.NEW_GOODWILL?.value,
      exchangeRatio: f.EXCHANGE_RATIO?.value,
      newSharesIssued: f.NEW_SHARES_ISSUED?.value,
      proFormaShares: f.PRO_FORMA_SHARES?.value,
      standaloneEps: standEps,
      proFormaEps: pfEps,
      accretionDollars: accrVal,
      accretionPct: f.ACCRETION_PCT?.value ?? impliedAccrPct,
      verdictLabel,
    },
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function buildMergerAuditMemoMarkdown(
  report: MergerAuditReport,
  meta?: EngagementMetadata,
): string {
  const cur = report.currency;
  const lines: string[] = [];
  lines.push(`# Crossfoot Institutional M&A PPA (ASC 805) & Accretion/Dilution Audit Memo`);
  lines.push("");
  if (meta?.clientName) lines.push(`- **Client / Transaction:** ${mdEsc(meta.clientName)}`);
  lines.push(`- **Source Workbook:** \`${mdEsc(report.sourceName)}\` (Sheet: \`${mdEsc(report.sheetEvaluated ?? "N/A")}\` · Structure: **${report.metrics.dealStructure ?? "STOCK"}**)`);
  lines.push(`- **Overall Verdict:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warning · ${report.failCount} Fail)`);
  if (report.metrics.purchaseEquityValue !== undefined) {
    lines.push(`- **Purchase Equity Value:** ${formatMoneyShort(report.metrics.purchaseEquityValue, cur)}`);
  }
  if (report.metrics.newGoodwillCreated !== undefined) {
    lines.push(
      `- **ASC 805 Goodwill Created:** ${formatMoneyShort(report.metrics.newGoodwillCreated, cur)}${
        report.metrics.newDtlCreated !== undefined ? ` (New DTL: ${formatMoneyShort(report.metrics.newDtlCreated, cur)})` : ""
      }`,
    );
  }
  if (report.metrics.proFormaEps !== undefined && report.metrics.standaloneEps !== undefined) {
    lines.push(
      `- **EPS Impact:** ${formatPerShare(report.metrics.standaloneEps, cur)} → ${formatPerShare(report.metrics.proFormaEps, cur)} (${
        report.metrics.accretionPct !== undefined ? formatPct(report.metrics.accretionPct) : "—"
      }${report.metrics.verdictLabel ? ` · **${report.metrics.verdictLabel}**` : ""})`,
    );
  }
  lines.push("");
  lines.push("## Deterministic M&A / ASC 805 Audit Checks");
  lines.push("| ID | Status | Check | Expected | Actual | Detail |");
  lines.push("| --- | --- | --- | ---: | ---: | --- |");
  for (const c of report.checks) {
    lines.push(
      `| ${c.id} | **${c.status}** | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | ${mdEsc(c.detail)} |`,
    );
  }
  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic M&A PPA & Accretion/Dilution verification)._`);
  return lines.join("\n");
}
