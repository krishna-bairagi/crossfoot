/**
 * Crossfoot v3.2.0 — Institutional Cap Table, Fully Diluted Share Waterfall,
 * Option Pool, SAFE / Convertible Note & ASC 260 Treasury Stock Method (TSM) EPS Dilution Audit Engine!
 *
 * Deterministically audits Series A-D VC financing models, S-1/10-K EPS footnotes, and M&A exit waterfalls:
 *  1. Fully Diluted Share Count Reconciliation: Sum(Shareholder Classes + Options + Pool + Warrants + SAFEs) === Reported FD Shares
 *  2. Ownership % Sum Proof: Sum(Class Ownership %) === 100.00% AND each Class Ownership % === Class Shares / FD Shares
 *  3. Pre-Money + New Investment === Post-Money Valuation & Implied Price Per Share === Post-Money / Post-Money FD Shares
 *  4. Option Pool % Tie-Out: Unallocated / Total Option Pool Shares / FD Shares === Reported Option Pool %
 *  5. SAFE / Convertible Note Conversion Math: Conversion Price === min(Valuation Cap / Pre-Money Shares, Round Price * (1 - Discount))
 *  6. ASC 260 Treasury Stock Method (TSM) Diluted Shares:
 *     - In-the-money options (`Strike < Share Price`): Incremental Shares = Options * (1 - Strike / Share Price)
 *     - Out-of-the-money options (`Strike >= Share Price`): ANTI-DILUTIVE -> 0 incremental shares!
 *  7. Basic & Diluted EPS Tie-Out + ASC 260 Anti-Dilution Guard:
 *     - Basic EPS === Net Income / Basic Shares; Diluted EPS === Net Income / Diluted Shares
 *     - HARD-FAIL if Net Income > 0 and Diluted EPS > Basic EPS, or Diluted Shares < Basic Shares!
 *  8. Fail-closed `CAPTABLE_EVAL_ERROR` detection halting dependent cap-table checks on Excel formula errors
 */

import {
  CROSSFOOT_VERSION,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type CapTableCheckKind =
  | "FD_SHARE_WATERFALL"
  | "OWNERSHIP_SUM_100"
  | "CLASS_OWNERSHIP_TIEOUT"
  | "POST_MONEY_BRIDGE"
  | "SHARE_PRICE_TIEOUT"
  | "OPTION_POOL_TIEOUT"
  | "SAFE_CONVERSION_PRICE"
  | "TSM_DILUTION_TIEOUT"
  | "TSM_ANTIDILUTIVE_GUARD"
  | "BASIC_EPS_TIEOUT"
  | "DILUTED_EPS_TIEOUT"
  | "EPS_ANTIDILUTION_GUARD"
  | "DILUTED_GEQ_BASIC_SHARES"
  | "CAPTABLE_EVAL_ERROR";

export type CapTableCheckStatus = "PASS" | "WARNING" | "FAIL";

export interface CapTableCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface CapTableHolderRow {
  label: string;
  shares: number;
  computedOwnershipPct?: number;
  reportedOwnershipPct?: number;
  ref?: CapTableCellRef;
}

export interface CapTableAuditCheck {
  id: string;
  kind: CapTableCheckKind;
  title: string;
  status: CapTableCheckStatus;
  severity: AuditSeverity;
  expectedValue?: number;
  actualValue?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: CapTableCellRef[];
}

export interface CapTableSummaryMetrics {
  basicShares?: number;
  fullyDilutedShares?: number;
  tsmDilutedShares?: number;
  tsmIncrementalShares?: number;
  sharePrice?: number;
  preMoneyValuation?: number;
  newInvestment?: number;
  postMoneyValuation?: number;
  optionPoolPct?: number;
  basicEps?: number;
  dilutedEps?: number;
  safeConversionPrice?: number;
}

export interface CapTableAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  holders: CapTableHolderRow[];
  metrics: CapTableSummaryMetrics;
  checks: CapTableAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface CapTableAuditOptions {
  materiality?: number;
}

type CapKey =
  | "PRE_MONEY_VALUATION"
  | "NEW_INVESTMENT"
  | "POST_MONEY_VALUATION"
  | "SHARE_PRICE"
  | "BASIC_SHARES"
  | "DILUTED_SHARES"
  | "FULLY_DILUTED_SHARES"
  | "OPTIONS_OUTSTANDING"
  | "OPTION_STRIKE_PRICE"
  | "UNALLOCATED_OPTION_POOL"
  | "REPORTED_OPTION_POOL_PCT"
  | "SAFE_PRINCIPAL"
  | "SAFE_VALUATION_CAP"
  | "SAFE_DISCOUNT_PCT"
  | "REPORTED_SAFE_CONVERSION_PRICE"
  | "NET_INCOME"
  | "REPORTED_BASIC_EPS"
  | "REPORTED_DILUTED_EPS";

interface CapObs {
  key: CapKey;
  label: string;
  value: number;
  rawValue: number;
  rawIsPercent: boolean;
  isAlreadyPctPoints: boolean;
  currency: string;
  unitScale: number;
  ref?: CapTableCellRef;
}

interface CapEvalErrorItem {
  ref: CapTableCellRef;
  key?: CapKey;
}

const CAP_RATE_KEYS = new Set<CapKey>(["REPORTED_OPTION_POOL_PCT", "SAFE_DISCOUNT_PCT"]);
const CAP_PER_SHARE_KEYS = new Set<CapKey>([
  "SHARE_PRICE",
  "OPTION_STRIKE_PRICE",
  "REPORTED_SAFE_CONVERSION_PRICE",
  "REPORTED_BASIC_EPS",
  "REPORTED_DILUTED_EPS",
]);
const CAP_MONEY_KEYS = new Set<CapKey>([
  "PRE_MONEY_VALUATION",
  "NEW_INVESTMENT",
  "POST_MONEY_VALUATION",
  "SAFE_PRINCIPAL",
  "SAFE_VALUATION_CAP",
  "NET_INCOME",
]);
const CAP_SHARE_KEYS = new Set<CapKey>([
  "BASIC_SHARES",
  "DILUTED_SHARES",
  "FULLY_DILUTED_SHARES",
  "OPTIONS_OUTSTANDING",
  "UNALLOCATED_OPTION_POOL",
]);

function detectSheetScaleAndCurrency(sheet: XlsxWorkbookModel["sheets"][number]): {
  moneyScale: number;
  shareScale: number;
  currency: string;
  hasExplicitCurrency: boolean;
} {
  let moneyScale = 1;
  let shareScale = 1;
  let currency = "USD";
  let hasExplicitCurrency = false;
  for (const c of sheet.cells.values()) {
    if (c.row > 4) continue;
    const raw =
      typeof c.cachedValue === "string"
        ? c.cachedValue
        : typeof c.evaluatedValue === "string"
          ? c.evaluatedValue
          : "";
    if (!raw) continue;
    const low = raw.toLowerCase();
    // Respect "except per share" — money/shares banner scale applies to totals, NEVER per-share prices/EPS!
    const sharesExplicit = /shares?\s+in\s+(millions?|thousands?)/i.exec(low);
    if (sharesExplicit) {
      shareScale = sharesExplicit[1]!.startsWith("m") ? 1e6 : 1e3;
    }
    if (/\b(?:in\s+)?billions\b|\(\s*[$€£¥]?\s*b(?:n)?\s*\)|[$€£]\s*b(?:n)?\b/i.test(low)) {
      moneyScale = 1e9;
    } else if (/\b(?:in\s+)?millions\b|\(\s*[$€£¥]?\s*m(?:m)?\s*\)|[$€£]\s*m(?:m)?\b/i.test(low)) {
      moneyScale = 1e6;
      // RT22-08: Never scale exact shares by 1e6 on "($ in millions, except shares & per share)" banners!
      if (!sharesExplicit && !/except\s+(?:per\s+)?shares?\b|shares?\s+in\s+actual|exact\s+shares/i.test(low) && /\bshares\b/i.test(low)) {
        shareScale = 1e6;
      }
    } else if (/\b(?:in\s+)?thousands\b|\(\s*[$€£¥]?\s*(?:000s?|k)\s*\)|[$€£]\s*(?:000s?|k)\b/i.test(low)) {
      moneyScale = 1e3;
      if (!sharesExplicit && !/except\s+(?:per\s+)?shares?\b|shares?\s+in\s+actual|exact\s+shares/i.test(low) && /\bshares\b/i.test(low)) {
        shareScale = 1e3;
      }
    }
    if (/€|\bEUR\b/i.test(raw)) {
      currency = "EUR";
      hasExplicitCurrency = true;
    } else if (/£|\bGBP\b/i.test(raw)) {
      currency = "GBP";
      hasExplicitCurrency = true;
    } else if (/\$|\bUSD\b/i.test(raw)) {
      currency = "USD";
      hasExplicitCurrency = true;
    }
  }
  return { moneyScale, shareScale, currency, hasExplicitCurrency };
}

function classifyCapKey(rawLabel: string): CapKey | null {
  const s = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!s) return null;

  if (/\bpre[- ]?money\s+valuation\b/.test(s)) return "PRE_MONEY_VALUATION";
  if (/\bpost[- ]?money\s+valuation\b/.test(s)) return "POST_MONEY_VALUATION";
  if (/\b(new\s+(?:money|investment|round|financing|capital)|round\s+size|investment\s+amount|series\s+[a-z0-9-]+\s+investment)\b/.test(s)) {
    return "NEW_INVESTMENT";
  }
  if (/\b(safe|convertible(?:\s+note)?)\s+(?:valuation\s+)?cap\b/.test(s)) return "SAFE_VALUATION_CAP";
  if (/\b(safe|convertible(?:\s+note)?)\s+discount(?:\s+rate|\s*%)?(?=$|[\s:;,.)\]])/.test(s)) return "SAFE_DISCOUNT_PCT";
  if (/\b(safe|convertible(?:\s+note)?)\s+conversion\s+price\b/.test(s)) return "REPORTED_SAFE_CONVERSION_PRICE";
  if (/\b(safe|convertible(?:\s+note)?)\s+(?:principal|amount|investment)\b/.test(s)) return "SAFE_PRINCIPAL";

  if (/\b(option\s+strike|exercise\s+price|waep|weighted\s+average\s+exercise\s+price|strike\s+price)\b/.test(s)) {
    return "OPTION_STRIKE_PRICE";
  }
  // RT22-03: Avoid `\b` after `%` (which always fails at EOL!) and require explicit `%`/`pct`/`percent` on Post-Money Option Pool!
  if (/\b(?:post[- ]?money\s+)?option\s+pool\s*(?:%|pct\b|percent(?:age)?\b)(?=$|[\s:;,.)\]])/.test(s)) {
    return "REPORTED_OPTION_POOL_PCT";
  }
  if (/\b(unallocated\s+(?:option\s+)?pool|available\s+option\s+pool|option\s+pool\s+(?:unallocated|available|reserve)|post[- ]?money\s+option\s+pool)\b/.test(s)) {
    return "UNALLOCATED_OPTION_POOL";
  }
  if (/\b(options?\s+(?:outstanding|granted|issued)|issued\s+options?|employee\s+options?|stock\s+options?)\b/.test(s)) {
    return "OPTIONS_OUTSTANDING";
  }

  if (/\b(basic\s+eps|basic\s+earnings\s+per\s+share)\b/.test(s)) return "REPORTED_BASIC_EPS";
  if (/\b(diluted\s+eps|diluted\s+earnings\s+per\s+share)\b/.test(s)) return "REPORTED_DILUTED_EPS";
  if (/\b(price\s+per\s+share|share\s+price|round\s+price|issue\s+price|stock\s+price|current\s+share\s+price|implied\s+share\s+price)\b/.test(s)) {
    return "SHARE_PRICE";
  }

  if (/\b(fully\s+diluted\s+shares?|total\s+fully\s+diluted|total\s+cap\s+table\s+shares?|total\s+fd\s+shares?|fd\s+shares?)\b/.test(s)) {
    return "FULLY_DILUTED_SHARES";
  }
  if (/\b(diluted\s+(?:weighted\s+average\s+)?shares?|weighted\s+average\s+diluted\s+shares?)\b/.test(s)) {
    return "DILUTED_SHARES";
  }
  if (/\b(basic\s+(?:weighted\s+average\s+)?shares?|weighted\s+average\s+basic\s+shares?|basic\s+shares?\s+outstanding)\b/.test(s)) {
    return "BASIC_SHARES";
  }

  // RT22-17: Support Net Loss, Net Income (Loss), and Net Income Available/Attributable to Common!
  if (/^net\s+(?:income|loss|income\s*\(\s*loss\s*\)|earnings)(?:\s+(?:attributable|available)\s+to\s+common(?:\s+stockholders|\s+shareholders)?)?$/.test(s)) {
    return "NET_INCOME";
  }
  return null;
}

function isHolderClassLabel(rawLabel: string): boolean {
  const s = rawLabel.trim().toLowerCase().replace(/\s+/g, " ");
  if (!s) return false;
  // RT22-01: Reject money/rate/assumption rows ("Series B Investment", "SAFE Principal", "Option Pool %") from holder rows!
  if (
    /\b(total|subtotal|fully\s+diluted|fd\s+shares|valuation|price|eps|discount|cap|strike|waep|net\s+income|net\s+loss|revenue|ebitda|check|sum|pct|percent|principal|investment|amount|round\s+size|financing|capital|proceeds)\b|%/.test(
      s,
    )
  ) {
    return false;
  }
  return /\b(founder|common|seed|series\s+[a-z0-9]|preferred|angel|investor|employee|option|esop|pool|warrant|rsu|safe|convertible|advisor|management)\b/.test(
    s,
  );
}

function normalizeRatePct(val: number, rawIsPercent: boolean, isAlreadyPctPoints: boolean): number {
  if (isAlreadyPctPoints) return val;
  if (rawIsPercent) return val * 100;
  if (val !== 0 && Math.abs(val) <= 1.0) return val * 100;
  return val;
}

function fmtShares(n: number): string {
  const abs = Math.abs(n);
  if (abs >= 1e6) return `${(n / 1e6).toFixed(3)}M`;
  if (abs >= 1e3) return `${Math.round(n).toLocaleString("en-US")}`;
  return `${Number(n.toFixed(2))}`;
}

function fmtMoney(v: number, currency: string): string {
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : "$";
  const abs = Math.abs(v);
  if (abs < 0.005) return `${sym}0.00`;
  const sgn = v < 0 ? "-" : "";
  if (abs >= 1e9) return `${sgn}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sgn}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sgn}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sgn}${sym}${abs.toFixed(2)}`;
}

function fmtPerShare(v: number, currency: string): string {
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : "$";
  return `${v < 0 ? "-" : ""}${sym}${Math.abs(v).toFixed(4)}`;
}

function mdEsc(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`")
    .trim();
}

function extractCapTableData(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): {
  obsMap: Map<CapKey, CapObs>;
  holders: CapTableHolderRow[];
  evalErrors: CapEvalErrorItem[];
  currency: string;
  sourceName: string;
  warnings: string[];
} {
  const obsMap = new Map<CapKey, CapObs>();
  const holders: CapTableHolderRow[] = [];
  const evalErrors: CapEvalErrorItem[] = [];
  const warnings: string[] = [];
  let currency = "USD";

  if (input.xlsxModel) {
    // RT22-17: Skip hidden scratch tabs (`!s.hidden`) and prefer dedicated cap-table/EPS sheets!
    const sortedSheets = [...input.xlsxModel.sheets]
      .filter((s) => !s.hidden && !s.name.startsWith("_Crossfoot_"))
      .sort((a, b) => {
        const aCap = /cap\s*table|cap_table|dilut|equity|eps|share|waterfall|round/i.test(a.name) ? 1 : 0;
        const bCap = /cap\s*table|cap_table|dilut|equity|eps|share|waterfall|round/i.test(b.name) ? 1 : 0;
        return bCap - aCap;
      });

    let foundHolderSheet: string | null = null;

    for (const sh of sortedSheets) {
      const { moneyScale, shareScale, currency: shCur, hasExplicitCurrency } = detectSheetScaleAndCurrency(sh);
      if (hasExplicitCurrency && obsMap.size === 0) currency = shCur;

      // RT22-02 & RT22-09: Require `c.col > 1` (skip A1 title banners!) AND pick the RIGHTMOST (latest-period) Shares/% columns!
      let sharesCol: number | null = null;
      let ownershipCol: number | null = null;
      const colHeaderText = new Map<number, string>();
      const headerCells = [...sh.cells.values()]
        .filter((c) => c.row <= 4 && c.col > 1)
        .sort((a, b) => a.col - b.col || a.row - b.row);
      for (const c of headerCells) {
        const txt =
          typeof c.cachedValue === "string"
            ? c.cachedValue.trim()
            : typeof c.evaluatedValue === "string"
              ? c.evaluatedValue.trim()
              : "";
        if (!txt) continue;
        colHeaderText.set(c.col, txt);
        const low = txt.toLowerCase();
        if (/\(\s*[$€£]?\s*in\b|except\s+(?:per\s+)?share/i.test(low)) continue;
        if (/\b(shares?|fd\s+shares?|post[- ]?money\s+shares?|count)\b/.test(low) && !/%|price|eps|val/i.test(low)) {
          sharesCol = c.col;
        }
        if (/%|\b(ownership|pct|stake)\b/.test(low)) {
          ownershipCol = c.col;
        }
      }

      const rowLabels = new Map<number, string>();
      const cellsByRow = new Map<number, XlsxWorkbookModel["sheets"][number]["cells"] extends Map<string, infer V> ? V[] : never>();
      for (const c of sh.cells.values()) {
        const arr = cellsByRow.get(c.row) ?? [];
        arr.push(c);
        cellsByRow.set(c.row, arr);
        if (c.col <= 2) {
          const txt =
            typeof c.cachedValue === "string"
              ? c.cachedValue.trim()
              : typeof c.evaluatedValue === "string"
                ? c.evaluatedValue.trim()
                : "";
          if (txt && (!rowLabels.has(c.row) || c.col === 1)) rowLabels.set(c.row, txt);
        }
      }

      const shHolders: CapTableHolderRow[] = [];
      let seenFdTotalRow = false;
      const sortedRows = [...cellsByRow.entries()].sort((a, b) => a[0] - b[0]);

      for (const [rowNum, rowCells] of sortedRows) {
        const label = rowLabels.get(rowNum) ?? "";
        if (!label) continue;
        const capKey = classifyCapKey(label);
        const numCells = rowCells
          .filter((c) => c.col > 1)
          .sort((a, b) => a.col - b.col);

        // Check for formula errors or unsupported formulas on cap table or holder rows (RT22-17!)
        let rowErrored = false;
        for (const c of numCells) {
          if (c.staleCheckStatus === "EVAL_ERROR" || c.rawType === "error") {
            if (capKey || (sharesCol !== null && !seenFdTotalRow && isHolderClassLabel(label))) {
              evalErrors.push({ ref: { sheet: sh.name, address: c.address, label }, key: capKey ?? undefined });
              rowErrored = true;
            }
          } else if (c.staleCheckStatus === "STALE_CHECK_UNSUPPORTED" && (capKey || (sharesCol !== null && !seenFdTotalRow && isHolderClassLabel(label)))) {
            warnings.push(`Unsupported formula at ${sh.name}!${c.address} (${label}) — using cached value; verify manually in Excel.`);
          }
        }
        if (rowErrored) continue;

        if (capKey) {
          // RT22-17: Allow an explicit standalone `REPORTED_OPTION_POOL_PCT` row to supersede an inferred pool-row %!
          const allowOverwrite = capKey === "REPORTED_OPTION_POOL_PCT" && obsMap.get(capKey)?.label.endsWith(" (%)");
          if (!obsMap.has(capKey) || allowOverwrite) {
            const numericCandidates = numCells.filter((c) => {
              const v =
                typeof c.evaluatedValue === "number"
                  ? c.evaluatedValue
                  : typeof c.cachedValue === "number"
                    ? c.cachedValue
                    : undefined;
              return v !== undefined && Number.isFinite(v);
            });
            const chosen =
              CAP_SHARE_KEYS.has(capKey) && sharesCol !== null
                ? numericCandidates.find((c) => c.col === sharesCol) ?? numericCandidates[numericCandidates.length - 1]
                : CAP_RATE_KEYS.has(capKey) && ownershipCol !== null
                  ? numericCandidates.find((c) => c.col === ownershipCol) ?? numericCandidates[numericCandidates.length - 1]
                  : numericCandidates[numericCandidates.length - 1];

            if (capKey === "UNALLOCATED_OPTION_POOL" && ownershipCol !== null) {
              const pctCell = numericCandidates.find((c) => c.col === ownershipCol);
              if (pctCell && !obsMap.has("REPORTED_OPTION_POOL_PCT")) {
                const pv = typeof pctCell.evaluatedValue === "number" ? pctCell.evaluatedValue : (pctCell.cachedValue as number);
                const isPctFmt = Boolean(pctCell.isPercentFmt) || Boolean(pctCell.numFmt && pctCell.numFmt.includes("%"));
                obsMap.set("REPORTED_OPTION_POOL_PCT", {
                  key: "REPORTED_OPTION_POOL_PCT",
                  label: `${label} (%)`,
                  value: pv,
                  rawValue: pv,
                  rawIsPercent: isPctFmt,
                  isAlreadyPctPoints: !isPctFmt && Math.abs(pv) > 1.0,
                  currency: hasExplicitCurrency ? shCur : currency,
                  unitScale: 1,
                  ref: { sheet: sh.name, address: pctCell.address, label: `${label} %` },
                });
              }
            }

            if (chosen) {
              const rawVal =
                typeof chosen.evaluatedValue === "number" ? chosen.evaluatedValue : (chosen.cachedValue as number);
              const isPctFmt = Boolean(chosen.isPercentFmt) || Boolean(chosen.numFmt && chosen.numFmt.includes("%"));
              if (!(CAP_MONEY_KEYS.has(capKey) && isPctFmt) && !(CAP_SHARE_KEYS.has(capKey) && isPctFmt)) {
                const scale = CAP_MONEY_KEYS.has(capKey)
                  ? moneyScale
                  : CAP_SHARE_KEYS.has(capKey)
                    ? shareScale
                    : 1;
                obsMap.set(capKey, {
                  key: capKey,
                  label,
                  value: scale > 1 ? rawVal * scale : rawVal,
                  rawValue: rawVal,
                  rawIsPercent: isPctFmt,
                  // RT22-15: Unformatted cell under `%`-labeled row (e.g. `Option Pool % = 1` or `SAFE Discount % = 1`) is already % points when >= 1!
                  isAlreadyPctPoints: !isPctFmt && /%/.test(label) && Math.abs(rawVal) >= 1.0,
                  currency: hasExplicitCurrency ? shCur : currency,
                  unitScale: scale,
                  ref: { sheet: sh.name, address: chosen.address, label },
                });
              }
            }
          }
        }

        if (capKey === "FULLY_DILUTED_SHARES") {
          seenFdTotalRow = true;
          continue;
        }

        // RT22-01: Only capture Shareholder Class rows ABOVE `Total Fully Diluted Shares`, and never non-share capKeys!
        if (!foundHolderSheet && !seenFdTotalRow && sharesCol !== null && (!capKey || CAP_SHARE_KEYS.has(capKey)) && isHolderClassLabel(label)) {
          const sc = numCells.find((c) => c.col === sharesCol);
          const sv =
            sc && typeof sc.evaluatedValue === "number"
              ? sc.evaluatedValue
              : sc && typeof sc.cachedValue === "number"
                ? sc.cachedValue
                : undefined;
          if (sc && sv !== undefined && Number.isFinite(sv) && sv >= 0) {
            const scaledShares = shareScale > 1 ? sv * shareScale : sv;
            let repPct: number | undefined;
            if (ownershipCol !== null) {
              const oc = numCells.find((c) => c.col === ownershipCol);
              const ov =
                oc && typeof oc.evaluatedValue === "number"
                  ? oc.evaluatedValue
                  : oc && typeof oc.cachedValue === "number"
                    ? oc.cachedValue
                    : undefined;
              if (oc && ov !== undefined && Number.isFinite(ov)) {
                const isPctFmt = Boolean(oc.isPercentFmt) || Boolean(oc.numFmt && oc.numFmt.includes("%"));
                repPct = normalizeRatePct(ov, isPctFmt, !isPctFmt && Math.abs(ov) > 1.0);
              }
            }
            shHolders.push({
              label,
              shares: scaledShares,
              reportedOwnershipPct: repPct,
              ref: { sheet: sh.name, address: sc.address, label },
            });
          }
        }
      }

      if (!foundHolderSheet && shHolders.length >= 2) {
        foundHolderSheet = sh.name;
        holders.push(...shHolders);
      }
    }
  }

  if (obsMap.size === 0 && holders.length === 0 && input.pdfModel) {
    if (input.pdfModel.isScannedOrLowText) {
      warnings.push("PDF appears scanned/low-text — Cap Table & Diluted EPS extraction may be incomplete.");
    }
    for (const cell of input.pdfModel.allNumericCells) {
      const k = classifyCapKey(cell.rowLabel);
      if (!k || obsMap.has(k)) continue;
      const val = Number(cell.parsed.valueMicro) / 1_000_000;
      if (!Number.isFinite(val)) continue;
      const isPct = cell.parsed.isPercent || /%/.test(cell.rawText);
      if ((CAP_MONEY_KEYS.has(k) || CAP_SHARE_KEYS.has(k)) && isPct) continue;
      obsMap.set(k, {
        key: k,
        label: cell.rowLabel,
        value: val,
        rawValue: val,
        rawIsPercent: isPct,
        isAlreadyPctPoints: isPct,
        currency: cell.parsed.currency ?? "USD",
        unitScale: 1,
      });
    }
  }

  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "cap_table";
  return { obsMap, holders, evalErrors, currency, sourceName, warnings };
}

/**
 * Execute the Institutional Cap Table, Option Pool, SAFE/Convertible & ASC 260 TSM EPS Dilution Audit!
 */
export function runCapTableAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: CapTableAuditOptions,
): CapTableAuditReport {
  const { obsMap, holders, evalErrors, currency, sourceName, warnings } = extractCapTableData(input);
  const checks: CapTableAuditCheck[] = [];
  let seq = 1;
  const pushCheck = (c: Omit<CapTableAuditCheck, "id">) => {
    checks.push({ id: `CAP-${seq++}`, ...c });
  };

  if (evalErrors.length > 0) {
    pushCheck({
      kind: "CAPTABLE_EVAL_ERROR",
      title: `Formula Error in Cap Table / EPS Schedule (${evalErrors.length} cell${evalErrors.length > 1 ? "s" : ""})`,
      status: "FAIL",
      severity: "RED",
      detail: `Model contains broken formula error cell(s): ${evalErrors.map((e) => `${e.ref.sheet}!${e.ref.address} (${e.ref.label ?? "cell"})`).join(", ")}. Dependent dilution checks halted (fail-closed).`,
      refs: evalErrors.map((e) => e.ref),
    });
  }

  const hasCoreCapData =
    holders.length >= 2 ||
    obsMap.has("FULLY_DILUTED_SHARES") ||
    obsMap.has("POST_MONEY_VALUATION") ||
    obsMap.has("SAFE_VALUATION_CAP") ||
    obsMap.has("SAFE_DISCOUNT_PCT") ||
    obsMap.has("REPORTED_SAFE_CONVERSION_PRICE") ||
    obsMap.has("OPTIONS_OUTSTANDING") ||
    obsMap.has("REPORTED_DILUTED_EPS") ||
    obsMap.has("REPORTED_BASIC_EPS");

  if (!hasCoreCapData && evalErrors.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      currency,
      overallStatus: "INCOMPLETE",
      holders: [],
      metrics: {},
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [...warnings, "No Cap Table, Option Pool, SAFE/Convertible, or Basic/Diluted EPS lines detected."],
    };
  }

  const userMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const moneyTol = (mag: number, scale: number): number => {
    const fpFloor = Math.max(1e-6, Math.abs(mag) * 1e-9);
    if (userMat !== undefined) return Math.max(userMat, fpFloor);
    return Math.max(1, scale >= 1e6 ? 5_000 : scale >= 1e3 ? 50 : 1, Math.min(Math.abs(mag) * 1e-4, 25_000), fpFloor);
  };
  const shareTol = (mag: number): number => {
    const fpFloor = Math.max(1e-4, Math.abs(mag) * 1e-9);
    if (userMat !== undefined) return Math.max(userMat, fpFloor);
    return Math.max(1, Math.min(Math.abs(mag) * 1e-4, 1_000), fpFloor);
  };

  const fdObs = obsMap.get("FULLY_DILUTED_SHARES");
  const basicObs = obsMap.get("BASIC_SHARES");
  const dilutedObs = obsMap.get("DILUTED_SHARES");
  const preObs = obsMap.get("PRE_MONEY_VALUATION");
  const newInvObs = obsMap.get("NEW_INVESTMENT");
  const postObs = obsMap.get("POST_MONEY_VALUATION");
  const priceObs = obsMap.get("SHARE_PRICE");
  const optOutObs = obsMap.get("OPTIONS_OUTSTANDING");
  const strikeObs = obsMap.get("OPTION_STRIKE_PRICE");
  const unallocPoolObs = obsMap.get("UNALLOCATED_OPTION_POOL");
  const repPoolPctObs = obsMap.get("REPORTED_OPTION_POOL_PCT");
  const safeCapObs = obsMap.get("SAFE_VALUATION_CAP");
  const safeDiscObs = obsMap.get("SAFE_DISCOUNT_PCT");
  const repSafePxObs = obsMap.get("REPORTED_SAFE_CONVERSION_PRICE");
  const niObs = obsMap.get("NET_INCOME");
  const repBasicEpsObs = obsMap.get("REPORTED_BASIC_EPS");
  const repDilEpsObs = obsMap.get("REPORTED_DILUTED_EPS");

  const sumHolderShares = holders.reduce((acc, h) => acc + h.shares, 0);
  const effFdShares = fdObs?.value ?? (holders.length >= 2 ? sumHolderShares : dilutedObs?.value);

  // Compute exact ownership % for every holder class
  if (effFdShares && effFdShares > 0) {
    for (const h of holders) {
      h.computedOwnershipPct = (h.shares / effFdShares) * 100;
    }
  }

  const metrics: CapTableSummaryMetrics = {
    basicShares: basicObs?.value,
    fullyDilutedShares: effFdShares,
    sharePrice: priceObs?.value,
    preMoneyValuation: preObs?.value,
    newInvestment: newInvObs?.value,
    postMoneyValuation: postObs?.value,
  };

  // ── Check 1: Fully Diluted Share Waterfall Reconciliation ──
  if (evalErrors.length === 0 && holders.length >= 2 && fdObs && fdObs.value > 0) {
    const diff = fdObs.value - sumHolderShares;
    const tol = shareTol(Math.max(fdObs.value, sumHolderShares));
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "FD_SHARE_WATERFALL",
      title: "Fully Diluted Share Count Reconciliation",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      expectedValue: sumHolderShares,
      actualValue: fdObs.value,
      formattedExpected: `${fmtShares(sumHolderShares)} shs`,
      formattedActual: `${fmtShares(fdObs.value)} shs`,
      detail: ok
        ? `Sum of ${holders.length} cap table classes (${fmtShares(sumHolderShares)}) ties exactly to Fully Diluted Shares (${fmtShares(fdObs.value)}).`
        : `Cap table share bridge breaks by ${fmtShares(diff)} shares — sum of classes (${fmtShares(sumHolderShares)}) != reported FD Shares (${fmtShares(fdObs.value)}). Check missing option pool, warrants, or hardcoded total.`,
      refs: [...holders.map((h) => h.ref), fdObs.ref].filter((r): r is CapTableCellRef => Boolean(r)),
    });
  }

  // ── Check 2: Ownership % Sum === 100.00% & Class Ownership % Tie-Outs ──
  const holdersWithPct = holders.filter((h) => h.reportedOwnershipPct !== undefined);
  if (evalErrors.length === 0 && holdersWithPct.length >= 2 && holdersWithPct.length === holders.length) {
    const sumPct = holdersWithPct.reduce((acc, h) => acc + h.reportedOwnershipPct!, 0);
    const okSum = Math.abs(sumPct - 100) <= 0.15;
    pushCheck({
      kind: "OWNERSHIP_SUM_100",
      title: "Cap Table Ownership % Sums to 100.0%",
      status: okSum ? "PASS" : "FAIL",
      severity: okSum ? "GREEN" : "RED",
      expectedValue: 100,
      actualValue: sumPct,
      formattedExpected: "100.00%",
      formattedActual: `${sumPct.toFixed(2)}%`,
      detail: okSum
        ? `All ${holdersWithPct.length} shareholder classes sum cleanly to ${sumPct.toFixed(2)}%.`
        : `Ownership percentages sum to ${sumPct.toFixed(2)}% instead of 100.00% (${sumPct - 100 >= 0 ? "+" : ""}${(sumPct - 100).toFixed(2)} pp variance) — check omitted option pool or broken denominator.`,
      refs: holdersWithPct.map((h) => h.ref).filter((r): r is CapTableCellRef => Boolean(r)),
    });

    if (effFdShares && effFdShares > 0) {
      let badClasses = 0;
      const badDetails: string[] = [];
      const badRefs: CapTableCellRef[] = [];
      for (const h of holdersWithPct) {
        const comp = (h.shares / effFdShares) * 100;
        const rep = h.reportedOwnershipPct!;
        if (Math.abs(rep - comp) > 0.25) {
          badClasses++;
          badDetails.push(`${h.label}: reported ${rep.toFixed(2)}% vs true ${comp.toFixed(2)}%`);
          if (h.ref) badRefs.push(h.ref);
        }
      }
      pushCheck({
        kind: "CLASS_OWNERSHIP_TIEOUT",
        title: "Per-Class Ownership % vs Fully Diluted Shares",
        status: badClasses === 0 ? "PASS" : "FAIL",
        severity: badClasses === 0 ? "GREEN" : "RED",
        expectedValue: 0,
        actualValue: badClasses,
        formattedExpected: "0 breaks",
        formattedActual: `${badClasses} break(s)`,
        detail:
          badClasses === 0
            ? `Every shareholder class ownership % ties to Class Shares / Fully Diluted Shares.`
            : `${badClasses} class(es) diverge from Class Shares / FD Shares: ${badDetails.join("; ")}.`,
        refs: badRefs,
      });
    }
  }

  // ── Check 3: Pre-Money + New Investment === Post-Money Valuation & Implied Share Price ──
  if (evalErrors.length === 0 && preObs && newInvObs && postObs) {
    const compPost = preObs.value + newInvObs.value;
    const diff = postObs.value - compPost;
    const tol = moneyTol(Math.max(Math.abs(postObs.value), Math.abs(compPost)), postObs.unitScale);
    const ok = Math.abs(diff) <= tol;
    pushCheck({
      kind: "POST_MONEY_BRIDGE",
      title: "Pre-Money + New Investment = Post-Money Valuation",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      expectedValue: compPost,
      actualValue: postObs.value,
      formattedExpected: fmtMoney(compPost, currency),
      formattedActual: fmtMoney(postObs.value, currency),
      detail: ok
        ? `Pre-Money (${fmtMoney(preObs.value, currency)}) + New Investment (${fmtMoney(newInvObs.value, currency)}) = Post-Money (${fmtMoney(postObs.value, currency)}).`
        : `Post-Money Valuation breaks by ${fmtMoney(diff, currency)}: Pre-Money + New Investment = ${fmtMoney(compPost, currency)} vs reported ${fmtMoney(postObs.value, currency)}.`,
      refs: [preObs.ref, newInvObs.ref, postObs.ref].filter((r): r is CapTableCellRef => Boolean(r)),
    });
  }

  if (evalErrors.length === 0 && postObs && effFdShares && effFdShares > 0 && priceObs && priceObs.value > 0) {
    const compPx = postObs.value / effFdShares;
    const ok = Math.abs(priceObs.value - compPx) <= Math.max(0.005, compPx * 0.005);
    pushCheck({
      kind: "SHARE_PRICE_TIEOUT",
      title: "Implied Share Price = Post-Money / Fully Diluted Shares",
      status: ok ? "PASS" : "FAIL",
      severity: ok ? "GREEN" : "RED",
      expectedValue: compPx,
      actualValue: priceObs.value,
      formattedExpected: fmtPerShare(compPx, currency),
      formattedActual: fmtPerShare(priceObs.value, currency),
      detail: ok
        ? `Reported Share Price (${fmtPerShare(priceObs.value, currency)}) ties to Post-Money / FD Shares (${fmtPerShare(compPx, currency)}).`
        : `Reported Share Price (${fmtPerShare(priceObs.value, currency)}) diverges from Post-Money / FD Shares (${fmtPerShare(compPx, currency)}) — check pre-money vs post-money share count denominator.`,
      refs: [priceObs.ref, postObs.ref, fdObs?.ref].filter((r): r is CapTableCellRef => Boolean(r)),
    });
  }

  // ── Check 4: Option Pool % Tie-Out ──
  if (evalErrors.length === 0 && unallocPoolObs && effFdShares && effFdShares > 0) {
    const compPoolPct = (unallocPoolObs.value / effFdShares) * 100;
    metrics.optionPoolPct = compPoolPct;
    if (repPoolPctObs) {
      const repPct = normalizeRatePct(repPoolPctObs.value, repPoolPctObs.rawIsPercent, repPoolPctObs.isAlreadyPctPoints);
      const ok = Math.abs(repPct - compPoolPct) <= 0.25;
      pushCheck({
        kind: "OPTION_POOL_TIEOUT",
        title: "Post-Money Unallocated Option Pool % Tie-Out",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: compPoolPct,
        actualValue: repPct,
        formattedExpected: `${compPoolPct.toFixed(2)}%`,
        formattedActual: `${repPct.toFixed(2)}%`,
        detail: ok
          ? `Reported Option Pool (${repPct.toFixed(2)}%) ties to Unallocated Pool / FD Shares (${compPoolPct.toFixed(2)}%).`
          : `Option Pool Shuffle mismatch: reported ${repPct.toFixed(2)}% vs true post-money Unallocated Pool / FD Shares = ${compPoolPct.toFixed(2)}%.`,
        refs: [repPoolPctObs.ref, unallocPoolObs.ref, fdObs?.ref].filter((r): r is CapTableCellRef => Boolean(r)),
      });
    }
  }

  // ── Check 5: SAFE / Convertible Note Conversion Price (`min(Cap / Pre-Money FD Shares, Round Price * (1 - Discount))`) ──
  // RT22-15: Prefer Pre-Money FD (`effFdShares - newInv / price`) over Common-only `basicObs`!
  const derivedPreFd =
    effFdShares && newInvObs && priceObs && priceObs.value > 0
      ? Math.max(0, effFdShares - newInvObs.value / priceObs.value)
      : undefined;
  const preSharesBase = derivedPreFd && derivedPreFd > 0 ? derivedPreFd : basicObs?.value;
  if (evalErrors.length === 0 && (safeCapObs || safeDiscObs) && priceObs && priceObs.value > 0) {
    const capPx = safeCapObs && preSharesBase && preSharesBase > 0 ? safeCapObs.value / preSharesBase : undefined;
    const discPct = safeDiscObs
      ? normalizeRatePct(safeDiscObs.value, safeDiscObs.rawIsPercent, safeDiscObs.isAlreadyPctPoints)
      : undefined;
    if (discPct !== undefined && (discPct < 0 || discPct >= 100)) {
      pushCheck({
        kind: "SAFE_CONVERSION_PRICE",
        title: "SAFE / Convertible Note Discount % Out of Bounds",
        status: "FAIL",
        severity: "RED",
        expectedValue: 20,
        actualValue: discPct,
        formattedExpected: "0% <= Discount < 100%",
        formattedActual: `${discPct.toFixed(2)}%`,
        detail: `Reported SAFE Discount (${discPct.toFixed(2)}%) is invalid — discount must be in [0%, 100%).`,
        refs: safeDiscObs?.ref ? [safeDiscObs.ref] : [],
      });
    } else {
      const discPx = discPct !== undefined ? priceObs.value * (1 - discPct / 100) : undefined;
      const candidates = [capPx, discPx].filter((x): x is number => x !== undefined && x > 0);
      if (candidates.length > 0) {
        const compSafePx = Math.min(...candidates);
        metrics.safeConversionPrice = compSafePx;
        if (repSafePxObs && repSafePxObs.value > 0) {
          const ok = Math.abs(repSafePxObs.value - compSafePx) <= Math.max(0.005, compSafePx * 0.005);
          pushCheck({
            kind: "SAFE_CONVERSION_PRICE",
            title: "SAFE / Convertible Note Conversion Price (Min of Cap & Discount)",
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: compSafePx,
            actualValue: repSafePxObs.value,
            formattedExpected: fmtPerShare(compSafePx, currency),
            formattedActual: fmtPerShare(repSafePxObs.value, currency),
            detail: ok
              ? `Reported SAFE Conversion Price (${fmtPerShare(repSafePxObs.value, currency)}) matches min(Cap Price${capPx ? ` ${fmtPerShare(capPx, currency)}` : ""}, Discount Price${discPx ? ` ${fmtPerShare(discPx, currency)}` : ""}).`
              : `SAFE Conversion Price error: reported ${fmtPerShare(repSafePxObs.value, currency)} vs investor-favorable min(Cap${capPx ? ` ${fmtPerShare(capPx, currency)}` : ""}, Discount${discPx ? ` ${fmtPerShare(discPx, currency)}` : ""}) = ${fmtPerShare(compSafePx, currency)}.`,
            refs: [repSafePxObs.ref, safeCapObs?.ref, safeDiscObs?.ref, priceObs.ref].filter(
              (r): r is CapTableCellRef => Boolean(r),
            ),
          });
        }
      }
    }
  }

  // ── Check 6: ASC 260 Treasury Stock Method (TSM) Diluted Shares & Anti-Dilutive Guards (Underwater + Net Loss!) ──
  if (evalErrors.length === 0 && basicObs && basicObs.value > 0 && optOutObs && optOutObs.value > 0 && strikeObs && priceObs && priceObs.value > 0) {
    const isNetLoss = Boolean(niObs && niObs.value <= 0);
    const isUnderwater = strikeObs.value >= priceObs.value;
    // RT22-05: Under ASC 260-10-45-17, on a Net Loss (NI <= 0), ALL options/warrants are anti-dilutive -> 0 incremental shares!
    const tsmIncr = isNetLoss || isUnderwater ? 0 : optOutObs.value * (1 - strikeObs.value / priceObs.value);
    const compTsmDiluted = basicObs.value + tsmIncr;
    metrics.tsmIncrementalShares = tsmIncr;
    metrics.tsmDilutedShares = compTsmDiluted;

    if (dilutedObs) {
      const diff = dilutedObs.value - compTsmDiluted;
      const tol = shareTol(Math.max(dilutedObs.value, compTsmDiluted));
      const ok = Math.abs(diff) <= tol;
      if ((isNetLoss || isUnderwater) && !ok && dilutedObs.value > basicObs.value + tol) {
        pushCheck({
          kind: "TSM_ANTIDILUTIVE_GUARD",
          title: isNetLoss
            ? "ASC 260-10-45-17 Net-Loss Anti-Dilutive Shares Included"
            : "ASC 260 Anti-Dilutive Underwater Options Included",
          status: "FAIL",
          severity: "RED",
          expectedValue: basicObs.value,
          actualValue: dilutedObs.value,
          formattedExpected: `${fmtShares(basicObs.value)} shs (0 incremental)`,
          formattedActual: `${fmtShares(dilutedObs.value)} shs`,
          detail: isNetLoss
            ? `Company reported Net Loss (${fmtMoney(niObs!.value, currency)}) — under ASC 260-10-45-17, ALL potential common shares are anti-dilutive and Diluted Shares MUST equal Basic Shares (${fmtShares(basicObs.value)})!`
            : `Options strike (${fmtPerShare(strikeObs.value, currency)}) >= share price (${fmtPerShare(priceObs.value, currency)}) — options are OUT-OF-THE-MONEY (anti-dilutive under ASC 260) and MUST contribute 0 incremental diluted shares!`,
          refs: [dilutedObs.ref, optOutObs.ref, strikeObs.ref, priceObs.ref, niObs?.ref].filter(
            (r): r is CapTableCellRef => Boolean(r),
          ),
        });
      } else {
        const usedGrossOptions = !ok && !isNetLoss && !isUnderwater && Math.abs(dilutedObs.value - (basicObs.value + optOutObs.value)) <= tol;
        pushCheck({
          kind: "TSM_DILUTION_TIEOUT",
          title: "ASC 260 Treasury Stock Method (TSM) Diluted Shares",
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compTsmDiluted,
          actualValue: dilutedObs.value,
          formattedExpected: `${fmtShares(compTsmDiluted)} shs`,
          formattedActual: `${fmtShares(dilutedObs.value)} shs`,
          detail: ok
            ? isNetLoss
              ? `Reported Diluted Shares (${fmtShares(dilutedObs.value)}) properly equals Basic Shares under ASC 260 net-loss anti-dilution rule.`
              : `Reported Diluted Shares (${fmtShares(dilutedObs.value)}) ties to TSM Basic (${fmtShares(basicObs.value)}) + Incremental (${fmtShares(tsmIncr)}).`
            : usedGrossOptions
              ? `Reported Diluted Shares (${fmtShares(dilutedObs.value)}) added 100% gross options (${fmtShares(optOutObs.value)}), omitting Treasury Stock Method buyback proceeds! True TSM Diluted Shares = ${fmtShares(compTsmDiluted)}.`
              : `Reported Diluted Shares (${fmtShares(dilutedObs.value)}) diverges from ASC 260 TSM (${fmtShares(compTsmDiluted)}) by ${fmtShares(diff)} shares.`,
          refs: [dilutedObs.ref, basicObs.ref, optOutObs.ref, strikeObs.ref, priceObs.ref].filter(
            (r): r is CapTableCellRef => Boolean(r),
          ),
        });
      }
    }
  }

  // ── Check 7: Diluted Shares >= Basic Shares & Basic/Diluted EPS Tie-Outs + ASC 260 Anti-Dilution Guard ──
  if (evalErrors.length === 0 && basicObs && dilutedObs && basicObs.value > 0) {
    if (dilutedObs.value + shareTol(basicObs.value) < basicObs.value) {
      pushCheck({
        kind: "DILUTED_GEQ_BASIC_SHARES",
        title: "Diluted Shares Less Than Basic Shares Violation",
        status: "FAIL",
        severity: "RED",
        expectedValue: basicObs.value,
        actualValue: dilutedObs.value,
        formattedExpected: `>= ${fmtShares(basicObs.value)}`,
        formattedActual: fmtShares(dilutedObs.value),
        detail: `Reported Diluted Shares (${fmtShares(dilutedObs.value)}) < Basic Shares (${fmtShares(basicObs.value)}) — impossible under ASC 260.`,
        refs: [dilutedObs.ref, basicObs.ref].filter((r): r is CapTableCellRef => Boolean(r)),
      });
    }
  }

  if (evalErrors.length === 0 && niObs && basicObs && basicObs.value > 0) {
    const compBasicEps = niObs.value / basicObs.value;
    metrics.basicEps = compBasicEps;
    if (repBasicEpsObs) {
      const ok = Math.abs(repBasicEpsObs.value - compBasicEps) <= 0.015;
      pushCheck({
        kind: "BASIC_EPS_TIEOUT",
        title: "Basic EPS Tie-Out (Net Income / Basic Shares)",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: compBasicEps,
        actualValue: repBasicEpsObs.value,
        formattedExpected: fmtPerShare(compBasicEps, currency),
        formattedActual: fmtPerShare(repBasicEpsObs.value, currency),
        detail: ok
          ? `Reported Basic EPS (${fmtPerShare(repBasicEpsObs.value, currency)}) ties to Net Income / Basic Shares.`
          : `Reported Basic EPS (${fmtPerShare(repBasicEpsObs.value, currency)}) diverges from Net Income / Basic Shares (${fmtPerShare(compBasicEps, currency)}).`,
        refs: [repBasicEpsObs.ref, niObs.ref, basicObs.ref].filter((r): r is CapTableCellRef => Boolean(r)),
      });
    }
  }

  // RT22-14: NEVER substitute ending FULLY_DILUTED_SHARES (incl. unallocated pool!) as an ASC 260 weighted-avg Diluted EPS denominator!
  const dilShareDenomVal = dilutedObs?.value ?? metrics.tsmDilutedShares;
  if (evalErrors.length === 0 && niObs && dilShareDenomVal && dilShareDenomVal > 0) {
    const compDilEps = niObs.value / dilShareDenomVal;
    metrics.dilutedEps = compDilEps;
    if (repDilEpsObs) {
      const ok = Math.abs(repDilEpsObs.value - compDilEps) <= 0.015;
      pushCheck({
        kind: "DILUTED_EPS_TIEOUT",
        title: "Diluted EPS Tie-Out (Net Income / Diluted Shares)",
        status: ok ? "PASS" : "FAIL",
        severity: ok ? "GREEN" : "RED",
        expectedValue: compDilEps,
        actualValue: repDilEpsObs.value,
        formattedExpected: fmtPerShare(compDilEps, currency),
        formattedActual: fmtPerShare(repDilEpsObs.value, currency),
        detail: ok
          ? `Reported Diluted EPS (${fmtPerShare(repDilEpsObs.value, currency)}) ties to Net Income / Diluted Shares.`
          : `Reported Diluted EPS (${fmtPerShare(repDilEpsObs.value, currency)}) diverges from Net Income / Diluted Shares (${fmtPerShare(compDilEps, currency)}).`,
        refs: [repDilEpsObs.ref, niObs.ref, dilutedObs?.ref].filter((r): r is CapTableCellRef => Boolean(r)),
      });
    }
  }

  // RT22-05: Under ASC 260, Diluted EPS can NEVER exceed Basic EPS on EITHER net income OR net loss (less-negative loss is anti-dilutive)!
  if (evalErrors.length === 0 && repBasicEpsObs && repDilEpsObs && repDilEpsObs.value > repBasicEpsObs.value + 0.005) {
    pushCheck({
      kind: "EPS_ANTIDILUTION_GUARD",
      title: "ASC 260 Anti-Dilutive EPS Violation (Diluted EPS > Basic EPS)",
      status: "FAIL",
      severity: "RED",
      expectedValue: repBasicEpsObs.value,
      actualValue: repDilEpsObs.value,
      formattedExpected: `<= ${fmtPerShare(repBasicEpsObs.value, currency)}`,
      formattedActual: fmtPerShare(repDilEpsObs.value, currency),
      detail: `Reported Diluted EPS (${fmtPerShare(repDilEpsObs.value, currency)}) exceeds Basic EPS (${fmtPerShare(repBasicEpsObs.value, currency)}) — violates ASC 260 anti-dilution prohibition (Diluted EPS can never be higher / less negative than Basic EPS)!`,
      refs: [repDilEpsObs.ref, repBasicEpsObs.ref].filter((r): r is CapTableCellRef => Boolean(r)),
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CapTableAuditReport["overallStatus"] =
    checks.length === 0
      ? "INCOMPLETE"
      : failCount > 0
        ? "FAIL"
        : warningCount > 0
          ? "WARNING"
          : "PASS";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus,
    holders,
    metrics,
    checks,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function buildCapTableMemoMarkdown(
  report: CapTableAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [
    `# Crossfoot Institutional Cap Table, SAFE & ASC 260 Diluted EPS Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdEsc(report.sourceName)} (${report.currency})`,
    `- **Audit Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  ];
  if (engagement?.clientName) lines.push(`- **Client / Target:** ${mdEsc(engagement.clientName)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdEsc(engagement.preparedBy)}`);
  lines.push(``);

  if (report.holders.length > 0) {
    lines.push(
      `## Fully Diluted Cap Table Waterfall`,
      ``,
      `| Security / Holder Class | Shares | Computed % | Reported % | Cell |`,
      `| --- | ---: | ---: | ---: | --- |`,
    );
    for (const h of report.holders) {
      lines.push(
        `| ${mdEsc(h.label)} | ${fmtShares(h.shares)} | ${h.computedOwnershipPct !== undefined ? `${h.computedOwnershipPct.toFixed(2)}%` : "—"} | ${h.reportedOwnershipPct !== undefined ? `${h.reportedOwnershipPct.toFixed(2)}%` : "—"} | ${h.ref ? `${mdEsc(h.ref.sheet)}!${h.ref.address}` : "—"} |`,
      );
    }
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(
      `## Deterministic Cap Table & ASC 260 Dilution Tie-Outs`,
      ``,
      `| ID | Check | Expected | Actual | Status | Cells | Detail |`,
      `| --- | --- | ---: | ---: | :---: | --- | --- |`,
    );
    for (const c of report.checks) {
      const cells = c.refs.length > 0 ? c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") : "—";
      lines.push(
        `| ${c.id} | ${mdEsc(c.title)} | ${mdEsc(c.formattedExpected ?? "—")} | ${mdEsc(c.formattedActual ?? "—")} | **${c.status}** | ${mdEsc(cells)} | ${mdEsc(c.detail)} |`,
      );
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdEsc(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}
