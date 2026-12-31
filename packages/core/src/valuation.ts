/**
 * Crossfoot v2.8.0 — Institutional DCF, Enterprise Value Bridge & LBO/Comps Valuation Audit Engine!
 *
 * Hardened through Round 18 Independent Staff Red-Team (`RT18-01`..`RT18-15`):
 *  - RT18-01: `dcfImpliedEquity` subtracts Debt, Preferred Stock, and Minority Interest (`Implied EV - Net Debt - Preferred - Minority`); warns if Preferred Stock is present in 2-component WACC!
 *  - RT18-02 & RT18-15: Tracks per-sheet `unitScale` (`$B`/`$M`/`$000s`), always normalizes explicit-banner sheets to base dollars, infers share-count unit scaling consistently with Market Cap / sheet banners, and inherits uniform statement scale on unbannered Valuation tabs with explicit warning!
 *  - RT18-03: Never divides percent-formatted values > 100% by 100 (catches 125% tax rate & 150% terminal growth!), and warns when an unformatted rate cell is heuristically scaled by `/100`.
 *  - RT18-04: Strictly honors explicit `--materiality 0` (applies 25/50 bps relative rounding tolerance only when materiality is omitted!).
 *  - RT18-05: Fail-closed `EVAL_ERROR` checking across ALL valuation inputs (never silently falls back to a Budget/lower-priority sheet when primary WACC/EBITDA/TV/EV errors!).
 *  - RT18-10: `--period` on static-only workbooks emits explicit `Requested period "..." not found` warning so CLI exits 1.
 *  - RT18-11: Escapes Markdown table pipes (`|`) and strips newlines (`\r`/`\n`) across ALL dynamic fields in `buildValuationMemoMarkdown()`.
 *  - RT18-12: Enforces `checkSameCurrency()` across ALL multiples (`FCF Yield`, `Unlevered FCF Yield`, `Net Debt / EBITDA`, `Implied Exit EV / EBITDA`), `CFO - CapEx`, and WACC weights!
 */

import { hasExplicitPeriod, normalizeFinancialLabel, normalizePeriodKey } from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  DECIMAL_SCALE,
  type AuditSeverity,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxWorkbookModel,
} from "./types.ts";

export type ValuationCheckStatus = "PASS" | "WARNING" | "FAIL";

export type ValuationCheckKind =
  | "EV_BRIDGE"
  | "MULTIPLE_TIE"
  | "WACC_TIE"
  | "GORDON_GROWTH"
  | "TV_CONCENTRATION"
  | "DCF_IMPLIED_PRICE"
  | "VALUATION_EVAL_ERROR";

export interface ValuationCellRef {
  sheet: string;
  address: string;
  label: string;
}

export interface ValuationBridgeLine {
  label: string;
  sign: "+" | "-" | "=";
  value: number;
  formattedValue: string;
  sourceLabel?: string;
  ref?: ValuationCellRef;
}

export interface ValuationMultiple {
  id: string;
  name: string;
  unit: "x" | "%";
  computed: number;
  formattedComputed: string;
  reported?: number;
  formattedReported?: string;
  variance?: number;
  status: ValuationCheckStatus;
  severity: AuditSeverity;
  formulaText: string;
  note: string;
  /** RT113-02: Underlying denominator value (Revenue, EBITDA, EBIT) for Cross-Pillar Consistency Engine. */
  denominatorValue?: number;
}

export interface ValuationAuditCheck {
  id: string;
  kind: ValuationCheckKind;
  title: string;
  status: ValuationCheckStatus;
  severity: AuditSeverity;
  expected?: number;
  actual?: number;
  variance?: number;
  formattedExpected?: string;
  formattedActual?: string;
  detail: string;
  refs: ValuationCellRef[];
}

export interface DcfAuditSummary {
  waccReported?: number;
  waccComputed?: number;
  terminalGrowth?: number;
  terminalValueReported?: number;
  terminalValueComputed?: number;
  pvTerminalValue?: number;
  pvForecastFcf?: number;
  impliedEnterpriseValue?: number;
  impliedEquityValue?: number;
  tvShareOfEvPct?: number;
  impliedSharePrice?: number;
  currentSharePrice?: number;
  upsidePct?: number;
}

export interface ValuationAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  periodEvaluated: string;
  availablePeriods: string[];
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  computedEv?: number;
  reportedEv?: number;
  evBridge: ValuationBridgeLine[];
  multiples: ValuationMultiple[];
  checks: ValuationAuditCheck[];
  dcfSummary?: DcfAuditSummary;
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

interface ValLineObs {
  label: string;
  normLabel: string;
  periodRaw: string;
  periodKey: string; // "" for static valuation/assumption column
  valueNum: number;
  rawUnscaledNum: number;
  sheetUnitScale: number;
  isPercent: boolean;
  isMultiple: boolean;
  currency?: string;
  isBudgetSheet?: boolean;
  isValuationSheet?: boolean;
  hasEvalError?: boolean;
  ref?: ValuationCellRef;
}

function periodRecencyRank(pKey: string): number {
  const mFy = /^(?:FY|YTD)_(\d{4})$/i.exec(pKey);
  if (mFy) return Number(mFy[1]) * 100 + (pKey.startsWith("YTD_") ? 85 : 99);
  const mM = /^M(\d+)_(\d{4})$/i.exec(pKey);
  if (mM) return Number(mM[2]) * 100 + Number(mM[1]) * 7;
  const mQ = /^Q([1-4])_(\d{4})$/i.exec(pKey);
  if (mQ) return Number(mQ[2]) * 100 + Number(mQ[1]) * 10;
  const mH = /^H([1-2])_(\d{4})$/i.exec(pKey);
  if (mH) return Number(mH[2]) * 100 + Number(mH[1]) * 25;
  const mY = /(?:^|[^0-9])(19\d{2}|20\d{2})(?:$|[^0-9])/.exec(pKey);
  if (mY) return Number(mY[1]) * 100 + 50;
  return 0;
}

function detectSheetUnitScale(sheetName: string, bannerTexts: string[]): number {
  const combined = `${sheetName} ${bannerTexts.join(" ")}`.toLowerCase();
  if (/\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?b(?:illions?|n)?\s*\)|\bin\s+billions\b/.test(combined)) return 1_000_000_000;
  if (/\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?(?:m(?:illions?|m)?|in\s+millions)\s*\)|\bin\s+millions\b/.test(combined)) {
    return 1_000_000;
  }
  if (
    /\(\s*(?:in\s*)?(?:\$|€|£|usd\s*)?(?:k|000'?s)\s*\)|\(\s*(?:in\s*)?thousands?\s*\)|\bin\s+(?:\$?000'?s|thousands)\b/.test(
      combined,
    )
  ) {
    return 1_000;
  }
  return 1;
}

function currencySymbol(code?: string): string {
  if (!code || code === "USD") return "$";
  if (code === "EUR") return "€";
  if (code === "GBP") return "£";
  if (code === "JPY") return "¥";
  return `${code} `;
}

function fmtMoney(n: number, currency?: string): string {
  if (!Number.isFinite(n)) return "N/A";
  const sym = currencySymbol(currency);
  const abs = Math.abs(n);
  if (abs < 0.005) return `${sym}0`;
  const sign = n < 0 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtPct(dec: number): string {
  return `${(dec * 100).toFixed(2)}%`;
}

function fmtMult(x: number): string {
  return `${x.toFixed(2)}x`;
}

/**
 * RT18-03: Normalize a rate to decimal without EVER dividing percent-formatted cells (`>100%` stays `>1.0`!).
 * Only heuristically divides unformatted cells in `(1, 100]` by `100` AND emits an explicit warning.
 */
function normalizeRateDecimal(obs: ValLineObs, warnings: string[]): number {
  const v = obs.valueNum;
  if (obs.isPercent) return v; // Both XLSX `isPercentFmt` and PDF post-`/100` are already exact decimals!
  if (Math.abs(v) > 1.0 && Math.abs(v) <= 100) {
    warnings.push(
      `Unformatted rate cell "${obs.label}" (${v}) was heuristically interpreted as ${v}% (${(v / 100).toFixed(4)}) — format as % for exact parsing.`,
    );
    return v / 100;
  }
  return v;
}

function isPerShareOrNonMonetaryLabel(normLabel: string): boolean {
  return /\b(share price|price per share|stock price|current price|implied share price|target price|eps|earnings per share|diluted shares|basic shares|shares outstanding|share count|multiple|ev ebitda|ev revenue|ev ebit|p e|pe ratio|wacc|cost of equity|cost of debt|tax rate|terminal growth|perpetuity growth|exit multiple|beta|risk free)\b/.test(
    normLabel,
  );
}

function isRateLabel(normLabel: string): boolean {
  return /\b(wacc|weighted average cost of capital|cost of equity|cost of debt|tax rate|effective tax rate|terminal growth|perpetuity growth|long term growth|fcf yield|risk free|equity risk premium|discount rate)\b/.test(
    normLabel,
  );
}

function isMultipleLabel(normLabel: string): boolean {
  return /\b(ev ebitda|ev to ebitda|ev revenue|ev to revenue|ev sales|ev ebit|ev to ebit|p e|pe ratio|price earnings|price to earnings|exit multiple|terminal multiple|net debt ebitda)\b/.test(
    normLabel,
  );
}

function countMatchedValuationConcepts(obs: ValLineObs[]): number {
  const concepts = new Set<string>();
  for (const o of obs) {
    if (o.hasEvalError) continue;
    const n = o.normLabel;
    if (/\b(market cap|market capitalization|equity value|implied equity value)\b/.test(n)) concepts.add("mcap");
    if (/\benterprise value\b/.test(n)) concepts.add("ev");
    if (/\b(total debt|long term debt|short term debt)\b/.test(n)) concepts.add("debt");
    if (/\bcash\b/.test(n) && !/\b(flow|beginning|ending|change|burn|restricted)\b/.test(n)) concepts.add("cash");
    if (/\b(wacc|weighted average cost of capital|discount rate)\b/.test(n)) concepts.add("wacc");
    if (/\b(terminal growth|perpetuity growth)\b/.test(n)) concepts.add("g");
    if (/\bterminal value\b/.test(n)) concepts.add("tv");
    if (/\bebitda\b/.test(n)) concepts.add("ebitda");
    if (/\brevenue\b|\bsales\b/.test(n) && !/\bcost of\b/.test(n)) concepts.add("rev");
    if (/\b(share price|stock price|diluted shares|shares outstanding)\b/.test(n)) concepts.add("shares");
  }
  return concepts.size;
}

function extractValuationObs(input: {
  pdfModel?: PdfExtractionResult;
  xlsxModel?: XlsxWorkbookModel;
}): { obs: ValLineObs[]; sourceName: string; warnings: string[] } {
  const warnings: string[] = [];
  const pdfObs: ValLineObs[] = [];

  if (input.pdfModel) {
    if (input.pdfModel.isScannedOrLowText) {
      warnings.push("PDF appears scanned or low-text — valuation metrics may be incomplete.");
    }
    for (const c of input.pdfModel.allNumericCells) {
      if (c.parsed.isBps) continue;
      const normLabel = normalizeFinancialLabel(c.rowLabel);
      if (!normLabel) continue;
      const periodRaw = c.colHeader.trim();
      const hasPeriod = hasExplicitPeriod(periodRaw);
      const periodKey = hasPeriod ? normalizePeriodKey(periodRaw) : "";
      const isMult = /x$/i.test(c.parsed.raw.trim()) || isMultipleLabel(normLabel);
      const rawNum = Number(c.parsed.valueMicro) / Number(DECIMAL_SCALE);
      if (!Number.isFinite(rawNum)) continue;
      // For PDF percent cells, valueMicro stores `10.0 * 1e6` for `10.0%` -> convert once to decimal `0.10`
      const val = c.parsed.isPercent ? rawNum / 100 : rawNum;
      pdfObs.push({
        label: c.rowLabel.trim(),
        normLabel,
        periodRaw: hasPeriod ? periodRaw : "Summary",
        periodKey,
        valueNum: val,
        rawUnscaledNum: val,
        sheetUnitScale: 1,
        isPercent: c.parsed.isPercent,
        isMultiple: isMult,
        currency: c.parsed.currency,
      });
    }
  }

  const xlsxObs: ValLineObs[] = [];
  const xlsxWarnings: string[] = [];
  if (input.xlsxModel) {
    const rawSheetScales = new Map<string, number>();
    const valSheetFlags = new Map<string, boolean>();
    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
      const banners: string[] = [];
      for (const c of sh.cells.values()) {
        if (c.row <= 4 && typeof c.cachedValue === "string") banners.push(c.cachedValue);
      }
      rawSheetScales.set(sh.name, detectSheetUnitScale(sh.name, banners));
      valSheetFlags.set(sh.name, /\b(val(?:uation)?|dcf|lbo|comps|multiples|ev|bridge|assumptions|summary)\b/i.test(sh.name));
    }

    // RT18-02 & RT18-15: Always normalize explicit-banner sheets (`$B`/`$M`/`$000s`) to base dollars!
    // If an unbannered Valuation tab coexists with uniformly-bannered statement tabs (e.g. `IS ($ in millions)`)
    // and the Valuation tab's monetary lines are small (< 100,000), inherit the statement scale with a clear warning!
    const nonValBannerScales = new Set<number>();
    for (const [shName, sc] of rawSheetScales.entries()) {
      if (!valSheetFlags.get(shName) && sc > 1) nonValBannerScales.add(sc);
    }
    const effectiveSheetScales = new Map<string, number>(rawSheetScales);
    if (nonValBannerScales.size === 1) {
      const uniformStmtScale = [...nonValBannerScales][0]!;
      for (const sh of input.xlsxModel.sheets) {
        if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
        if (valSheetFlags.get(sh.name) && (rawSheetScales.get(sh.name) ?? 1) === 1) {
          // Inspect monetary magnitudes on this unbannered Valuation tab (with col-A label fallback!)
          const colALabels = new Map<number, string>();
          for (const c of sh.cells.values()) {
            if (c.col === 1 && typeof c.cachedValue === "string" && c.cachedValue.trim()) {
              colALabels.set(c.row, c.cachedValue.trim());
            }
          }
          let maxMon = 0;
          for (const c of sh.cells.values()) {
            if (c.isDateFmt || c.isPercentFmt) continue;
            const lbl = normalizeFinancialLabel(c.rowLabel || colALabels.get(c.row) || "");
            if (!lbl || isPerShareOrNonMonetaryLabel(lbl)) continue;
            if (!/\b(market cap|equity value|enterprise value|debt|cash|terminal value|pv of|revenue|ebitda|fcf)\b/.test(lbl)) {
              continue;
            }
            const v =
              typeof c.evaluatedValue === "number" && Number.isFinite(c.evaluatedValue)
                ? Math.abs(c.evaluatedValue)
                : typeof c.cachedValue === "number" && Number.isFinite(c.cachedValue)
                  ? Math.abs(c.cachedValue)
                  : 0;
            if (v > maxMon) maxMon = v;
          }
          if (maxMon > 0 && maxMon < 100_000) {
            effectiveSheetScales.set(sh.name, uniformStmtScale);
            const unitLabel = uniformStmtScale === 1e9 ? "$B" : uniformStmtScale === 1e6 ? "$M" : "$000s";
            xlsxWarnings.push(
              `Sheet "${sh.name}" lacks an explicit unit banner — inherited ${unitLabel} scale from financial statement tabs (add an explicit unit header to avoid ambiguity).`,
            );
          }
        }
      }
    }

    const distinctScales = new Set(effectiveSheetScales.values());
    if (distinctScales.size > 1) {
      xlsxWarnings.push(
        "Detected mixed sheet unit scales (e.g. $M vs $000s) — normalized monetary valuation inputs to base dollars.",
      );
    }

    for (const sh of input.xlsxModel.sheets) {
      if (sh.hidden || sh.name.startsWith("_Crossfoot_")) continue;
      const scale = effectiveSheetScales.get(sh.name) ?? 1;
      const isBudgetSheet = /\b(budget|plan|target)\b/i.test(sh.name);
      const isValuationSheet = valSheetFlags.get(sh.name) ?? false;

      const rowLabelsByRow = new Map<number, string>();
      for (const c of sh.cells.values()) {
        if (c.col === 1 && typeof c.cachedValue === "string" && c.cachedValue.trim()) {
          rowLabelsByRow.set(c.row, c.cachedValue.trim());
        }
      }

      for (const c of sh.cells.values()) {
        if (c.isDateFmt) continue;
        const rowLabel = (c.rowLabel || rowLabelsByRow.get(c.row) || "").trim();
        if (!rowLabel) continue;
        const normLabel = normalizeFinancialLabel(rowLabel);
        if (!normLabel) continue;

        const periodRaw = (c.colHeader || "").trim();
        const hasPeriod = hasExplicitPeriod(periodRaw);
        const periodKey = hasPeriod ? normalizePeriodKey(periodRaw) : "";

        const isStaticValHeader =
          !hasPeriod &&
          (isValuationSheet ||
            /^(value|amount|assumption|assumptions|input|inputs|implied|current|summary|dcf|ev|metric|ltm|ntm|ttm)$/i.test(
              periodRaw,
            ) ||
            (c.col === 2 &&
              (isRateLabel(normLabel) ||
                isMultipleLabel(normLabel) ||
                /\b(market cap|equity value|enterprise value|terminal value|share price|diluted shares|shares outstanding|pv of|present value)\b/.test(
                  normLabel,
                ))));

        if (!hasPeriod && !isStaticValHeader) continue;

        const ref: ValuationCellRef = { sheet: sh.name, address: c.address, label: rowLabel };
        if (c.staleCheckStatus === "EVAL_ERROR") {
          xlsxObs.push({
            label: rowLabel,
            normLabel,
            periodRaw: hasPeriod ? periodRaw : "Summary",
            periodKey,
            valueNum: NaN,
            rawUnscaledNum: NaN,
            sheetUnitScale: scale,
            isPercent: Boolean(c.isPercentFmt),
            isMultiple: isMultipleLabel(normLabel),
            isBudgetSheet,
            isValuationSheet,
            hasEvalError: true,
            ref,
          });
          continue;
        }

        const val =
          typeof c.evaluatedValue === "number" && Number.isFinite(c.evaluatedValue)
            ? c.evaluatedValue
            : typeof c.cachedValue === "number" && Number.isFinite(c.cachedValue)
              ? c.cachedValue
              : undefined;
        if (val === undefined) continue;

        const isMult = isMultipleLabel(normLabel) || (c.numFmt ? /"x"/i.test(c.numFmt) : false);
        const isPct = Boolean(c.isPercentFmt);
        // Never scale percentages, multiples, per-share prices, or raw share counts here (share counts resolved contextually below!)
        const shouldScale = !isPct && !isMult && !isPerShareOrNonMonetaryLabel(normLabel);
        const scaledVal = shouldScale ? val * scale : val;

        let currency: string | undefined;
        if (c.numFmt) {
          if (c.numFmt.includes("€") || /EUR/i.test(c.numFmt)) currency = "EUR";
          else if (c.numFmt.includes("£") || /GBP/i.test(c.numFmt)) currency = "GBP";
          else if (c.numFmt.includes("¥") || /JPY/i.test(c.numFmt)) currency = "JPY";
          else if (c.numFmt.includes("$") || /USD/i.test(c.numFmt)) currency = "USD";
        }

        xlsxObs.push({
          label: rowLabel,
          normLabel,
          periodRaw: hasPeriod ? periodRaw : "Summary",
          periodKey,
          valueNum: scaledVal,
          rawUnscaledNum: val,
          sheetUnitScale: scale,
          isPercent: isPct,
          isMultiple: isMult,
          currency,
          isBudgetSheet,
          isValuationSheet,
          ref,
        });
      }
    }
  }

  const pdfScore = countMatchedValuationConcepts(pdfObs);
  const xlsxScore = countMatchedValuationConcepts(xlsxObs);
  if (xlsxScore >= pdfScore && (xlsxScore > 0 || (pdfScore === 0 && xlsxObs.length > 0)) && input.xlsxModel) {
    return { obs: xlsxObs, sourceName: input.xlsxModel.fileName, warnings: [...warnings, ...xlsxWarnings] };
  }
  if (pdfObs.length > 0 && input.pdfModel) {
    return { obs: pdfObs, sourceName: input.pdfModel.fileName, warnings };
  }
  return {
    obs: [],
    sourceName: input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "document",
    warnings: [...warnings, ...xlsxWarnings],
  };
}

function findLine(
  lines: ValLineObs[],
  exactRe: RegExp,
  broadRe: RegExp,
  excludeRe?: RegExp,
  preferValuationSheet = false,
): ValLineObs | undefined {
  const valid = lines.filter((l) => !excludeRe || !excludeRe.test(l.normLabel));
  const passes: Array<(l: ValLineObs) => boolean> = preferValuationSheet
    ? [
        (l) => !l.isBudgetSheet && Boolean(l.isValuationSheet) && exactRe.test(l.normLabel),
        (l) => !l.isBudgetSheet && exactRe.test(l.normLabel),
        (l) => !l.isBudgetSheet && Boolean(l.isValuationSheet) && broadRe.test(l.normLabel),
        (l) => !l.isBudgetSheet && /\btotal\b/.test(l.normLabel) && broadRe.test(l.normLabel),
        (l) => !l.isBudgetSheet && broadRe.test(l.normLabel),
        (l) => exactRe.test(l.normLabel),
        (l) => broadRe.test(l.normLabel),
      ]
    : [
        (l) => !l.isBudgetSheet && exactRe.test(l.normLabel),
        (l) => !l.isBudgetSheet && /\btotal\b/.test(l.normLabel) && broadRe.test(l.normLabel),
        (l) => !l.isBudgetSheet && broadRe.test(l.normLabel),
        (l) => exactRe.test(l.normLabel),
        (l) => /\btotal\b/.test(l.normLabel) && broadRe.test(l.normLabel),
        (l) => broadRe.test(l.normLabel),
      ];
  for (const pred of passes) {
    const hit = valid.find(pred);
    if (hit) return hit;
  }
  return undefined;
}

/** RT18-05: Fail-closed line lookup — searches raw lines including `EVAL_ERROR` so Budget/lower tabs NEVER shadow an errored primary cell! */
function findCleanOrBlock(
  rawLines: ValLineObs[],
  exactRe: RegExp,
  broadRe: RegExp,
  excludeRe: RegExp | undefined,
  preferValuationSheet: boolean,
  warnings: string[],
  metricDesc: string,
): { obs?: ValLineObs; blockedByError: boolean } {
  const hit = findLine(rawLines, exactRe, broadRe, excludeRe, preferValuationSheet);
  if (!hit) return { obs: undefined, blockedByError: false };
  if (hit.hasEvalError) {
    warnings.push(`Blocked ${metricDesc} because primary cell "${hit.label}" contains a formula evaluation error.`);
    return { obs: undefined, blockedByError: true };
  }
  return { obs: hit, blockedByError: false };
}

function checkSameCurrency(
  items: Array<ValLineObs | undefined>,
  checkName: string,
  warnings: string[],
): { ok: boolean; currency: string } {
  const seen = new Set<string>();
  for (const it of items) {
    if (it?.currency) seen.add(it.currency);
  }
  if (seen.size > 1) {
    warnings.push(`Skipped ${checkName} due to mixed currencies (${[...seen].join(" vs ")}).`);
    return { ok: false, currency: [...seen][0]! };
  }
  return { ok: true, currency: [...seen][0] ?? "USD" };
}

/** RT18-02: Resolve Diluted Shares to actual raw share count respecting sheet unit banners (`in millions, except per share data`). */
function resolveEffectiveShareCount(
  dilutedShares: ValLineObs | undefined,
  sharePrice: ValLineObs | undefined,
  marketCapVal: number | undefined,
): number | undefined {
  if (!dilutedShares || dilutedShares.valueNum <= 0) return undefined;
  const raw = dilutedShares.rawUnscaledNum;
  const sc = dilutedShares.sheetUnitScale;
  if (sc <= 1) return raw;
  // Already looks like raw share count (>= 1M shares on a $M/$000s sheet)
  if (raw >= 1_000_000) return raw;
  // Cross-check against explicit Market Cap & Share Price when both are available
  if (marketCapVal !== undefined && marketCapVal > 0 && sharePrice && sharePrice.valueNum > 0) {
    const impliedUnscaled = sharePrice.valueNum * raw;
    const impliedScaled = sharePrice.valueNum * raw * sc;
    const errUnscaled = Math.abs(impliedUnscaled / marketCapVal - 1);
    const errScaled = Math.abs(impliedScaled / marketCapVal - 1);
    return errScaled <= errUnscaled ? raw * sc : raw;
  }
  // Standard institutional convention: "($ in millions, except per share data)" -> share counts are in millions!
  return raw * sc;
}

/**
 * Run institutional DCF, Enterprise Value Bridge & LBO/Comps Valuation Audit on an XLSX model or PDF deck.
 */
export function runValuationAudit(
  input: {
    pdfModel?: PdfExtractionResult;
    xlsxModel?: XlsxWorkbookModel;
  },
  opts?: { period?: string; materiality?: number },
): ValuationAuditReport {
  const { obs, sourceName, warnings } = extractValuationObs(input);
  // RT18-04: Strictly honor explicit `--materiality` (including `0`!); only apply relative rounding tolerance when omitted!
  const hasExplicitMateriality =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0;
  const materiality = hasExplicitMateriality ? opts!.materiality! : 0.01;
  const tolFor = (base: number, relPct: number): number =>
    hasExplicitMateriality ? materiality : Math.max(materiality, Math.abs(base) * relPct);

  const periodLabelByKey = new Map<string, string>();
  const byPeriod = new Map<string, ValLineObs[]>();
  const staticLines: ValLineObs[] = [];

  for (const o of obs) {
    if (!o.periodKey) {
      staticLines.push(o);
      continue;
    }
    if (!periodLabelByKey.has(o.periodKey)) periodLabelByKey.set(o.periodKey, o.periodRaw);
    const arr = byPeriod.get(o.periodKey) ?? [];
    arr.push(o);
    byPeriod.set(o.periodKey, arr);
  }

  const sortedKeys = [...periodLabelByKey.keys()].sort(
    (a, b) => periodRecencyRank(a) - periodRecencyRank(b) || a.localeCompare(b),
  );
  const availablePeriods = sortedKeys.map((k) => periodLabelByKey.get(k)!);

  if (sortedKeys.length === 0 && staticLines.length === 0) {
    warnings.push("No valuation, Enterprise Value, DCF, or financial statement lines found to audit.");
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      periodEvaluated: "N/A",
      availablePeriods: [],
      currency: "USD",
      overallStatus: "INCOMPLETE",
      evBridge: [],
      multiples: [],
      checks: [],
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  // RT18-10: Warn on missing `--period` even for static-only workbooks (`sortedKeys.length === 0`) so CLI exits 1!
  const reqKey = opts?.period ? normalizePeriodKey(opts.period) : "";
  if (opts?.period !== undefined && (!opts.period.trim() || !reqKey || !periodLabelByKey.has(reqKey))) {
    const availMsg = availablePeriods.length > 0 ? availablePeriods.join(", ") : "none — static summary only";
    warnings.push(`Requested period "${opts.period}" not found (available: ${availMsg}) — using latest period.`);
  }

  const targetKey =
    reqKey && periodLabelByKey.has(reqKey)
      ? reqKey
      : sortedKeys.length > 0
        ? sortedKeys[sortedKeys.length - 1]!
        : "";
  const pLabel = targetKey ? periodLabelByKey.get(targetKey)! : "Summary";

  const combinedRaw = [...(targetKey ? (byPeriod.get(targetKey) ?? []) : []), ...staticLines];

  const checks: ValuationAuditCheck[] = [];
  const multiples: ValuationMultiple[] = [];
  const evBridge: ValuationBridgeLine[] = [];
  let checkSeq = 1;
  let multSeq = 1;

  // Fail-closed: report every formula EVAL_ERROR cell in valuation inputs!
  const errored = combinedRaw.filter((l) => l.hasEvalError);
  if (errored.length > 0) {
    checks.push({
      id: `VAL-${checkSeq++}`,
      kind: "VALUATION_EVAL_ERROR",
      title: "Valuation Formula Evaluation Error",
      status: "FAIL",
      severity: "RED",
      detail: `${errored.length} valuation cell(s) evaluate to an Excel formula error: ${errored
        .slice(0, 5)
        .map((e) => (e.ref ? `${e.ref.sheet}!${e.ref.address} (${e.label})` : e.label))
        .join(", ")}.`,
      refs: errored.map((e) => e.ref).filter((r): r is ValuationCellRef => Boolean(r)),
    });
  }

  const clean = combinedRaw.filter((l) => !l.hasEvalError);

  // Detect credit-negative BS convention
  const totalAssets = findLine(clean, /^total assets$/, /\btotal assets\b/, /\b(current|non current|intangible|fixed|other)\b/);
  const totalLiab = findLine(clean, /^total liabilities$/, /\btotal liabilities\b/, /\b(current|non current|equity)\b/);
  const curLiab = findLine(clean, /^total current liabilities$/, /\bcurrent liabilities\b/, /\bother\b/);
  const creditNegBs =
    (curLiab !== undefined && curLiab.valueNum < 0) ||
    (totalAssets !== undefined && totalAssets.valueNum > 0 && totalLiab !== undefined && totalLiab.valueNum < 0);

  // --- Extract Core Valuation & Financial Lines (RT18-05: ALL searched on `combinedRaw` fail-closed!) ---
  const marketCapRaw = findLine(
    combinedRaw,
    /^(?:market cap|market capitalization|equity value|equity market value)$/,
    /\b(?:market cap|market capitalization|equity value)\b/,
    /\b(implied|book|enterprise|return on|stockholders|shareholders|total equity|per share)\b/,
    true,
  );
  const { obs: sharePrice } = findCleanOrBlock(
    combinedRaw,
    /^(?:share price|current share price|stock price|price per share)$/,
    /\b(?:current )?(?:share price|stock price|price per share)\b/,
    /\b(implied|target|dcf|52 week|high|low)\b/,
    true,
    warnings,
    "Share Price",
  );
  const { obs: dilutedShares } = findCleanOrBlock(
    combinedRaw,
    /^(?:diluted shares|diluted shares outstanding|shares outstanding|fully diluted shares|weighted average diluted shares)$/,
    /\b(?:fully )?(?:diluted )?shares(?: outstanding)?\b/,
    /\b(price|per share|repurchase|buyback|treasury)\b/,
    true,
    warnings,
    "Diluted Shares",
  );
  const totalDebtRaw = findLine(
    combinedRaw,
    /^(?:total debt|gross debt|total borrowings|total financial debt)$/,
    /\b(?:total debt|gross debt|total borrowings)\b/,
    /\b(net debt|to ebitda|to equity|ratio|service|cost of)\b/,
  );
  const stDebtRaw = findLine(
    combinedRaw,
    /^(?:short term debt|current portion of long term debt|short term borrowings)$/,
    /\b(?:short term debt|current portion of (?:long term )?debt|short term borrowings)\b/,
    /\b(cost of)\b/,
  );
  const ltDebtRaw = findLine(
    combinedRaw,
    /^(?:long term debt|long term borrowings|senior debt)$/,
    /\b(?:long term debt|long term borrowings)\b/,
    /\b(current portion|cost of)\b/,
  );
  const preferredRaw = findLine(
    combinedRaw,
    /^(?:preferred stock|preferred equity)$/,
    /\bpreferred (?:stock|equity|shares)\b/,
    /\b(dividend|dividends)\b/,
  );
  const minorityRaw = findLine(
    combinedRaw,
    /^(?:minority interest|noncontrolling interest|non controlling interest)$/,
    /\b(?:minority interest|non ?controlling interest)\b/,
    /\b(income|loss|attributable)\b/,
  );
  const cashRaw = findLine(
    combinedRaw,
    /^(?:cash|cash and cash equivalents|cash and equivalents|unrestricted cash)$/,
    /\bcash and (?:cash )?equivalents\b/,
    /\b(beginning|ending|end of|beginning of|change|flow|burn|restricted|conversion)\b/,
  );
  const mktSecRaw = findLine(
    combinedRaw,
    /^(?:marketable securities|short term investments)$/,
    /\b(?:marketable securities|short term investments)\b/,
    /\b(cash and|change|purchase|sale|proceeds)\b/,
  );
  const reportedEvRaw = findLine(
    combinedRaw,
    /^(?:enterprise value|reported enterprise value|ev|total enterprise value)$/,
    /\b(?:total )?enterprise value\b/,
    /\b(implied|ebitda|revenue|sales|ebit|multiple|ratio|fcf|to)\b/,
    true,
  );
  if (reportedEvRaw?.hasEvalError) {
    warnings.push(`Blocked Reported Enterprise Value because "${reportedEvRaw.label}" contains a formula error.`);
  }

  const detectedCurrency =
    marketCapRaw?.currency ??
    reportedEvRaw?.currency ??
    cashRaw?.currency ??
    totalDebtRaw?.currency ??
    clean.find((l) => l.currency)?.currency ??
    "USD";

  // --- RT18-01: Hoist Capital Structure Components (Debt, Preferred, Minority, Cash, Net Debt) ---
  const absClaim = (o: ValLineObs) => (creditNegBs && o.valueNum < 0 ? -o.valueNum : Math.abs(o.valueNum));
  const capStructErrLines = [totalDebtRaw, stDebtRaw, ltDebtRaw, preferredRaw, minorityRaw, cashRaw, mktSecRaw].filter(
    (x) => x?.hasEvalError,
  );
  const capStructValid = capStructErrLines.length === 0;
  let debtVal = 0;
  let prefVal = 0;
  let minVal = 0;
  let cashVal = 0;
  let mktVal = 0;
  let totalCash = 0;
  let netDebtVal: number | undefined;
  let debtObsList: ValLineObs[] = [];

  if (capStructValid) {
    if (totalDebtRaw) {
      debtVal = absClaim(totalDebtRaw);
      debtObsList = [totalDebtRaw];
    } else {
      const stVal = stDebtRaw ? absClaim(stDebtRaw) : 0;
      const ltVal = ltDebtRaw ? absClaim(ltDebtRaw) : 0;
      debtVal = stVal + ltVal;
      debtObsList = [stDebtRaw, ltDebtRaw].filter((x): x is ValLineObs => Boolean(x));
    }
    prefVal = preferredRaw ? absClaim(preferredRaw) : 0;
    minVal = minorityRaw ? absClaim(minorityRaw) : 0;
    cashVal = cashRaw ? Math.max(0, cashRaw.valueNum) : 0;
    mktVal =
      mktSecRaw && !(cashRaw && /marketable|short term investment/.test(cashRaw.normLabel))
        ? Math.max(0, mktSecRaw.valueNum)
        : 0;
    totalCash = cashVal + mktVal;
    if (totalDebtRaw || stDebtRaw || ltDebtRaw || cashRaw || mktSecRaw) {
      netDebtVal = debtVal - totalCash;
    }
  }

  // Resolve Market Cap (explicit OR derived from Share Price × effective Diluted Shares — RT18-02!)
  let marketCapVal: number | undefined;
  let marketCapObs: ValLineObs | undefined;
  let marketCapDerivedNote: string | undefined;
  const effectiveShares = resolveEffectiveShareCount(
    dilutedShares,
    sharePrice,
    marketCapRaw && !marketCapRaw.hasEvalError ? marketCapRaw.valueNum : undefined,
  );

  if (marketCapRaw && !marketCapRaw.hasEvalError) {
    marketCapVal = marketCapRaw.valueNum;
    marketCapObs = marketCapRaw;
  } else if (!marketCapRaw && sharePrice && effectiveShares !== undefined && sharePrice.valueNum > 0) {
    marketCapVal = sharePrice.valueNum * effectiveShares;
    marketCapObs = sharePrice;
    marketCapDerivedNote = `${fmtMoney(sharePrice.valueNum, detectedCurrency)}/sh × ${effectiveShares.toLocaleString("en-US")} shares`;
  }

  // --- 1. ENTERPRISE VALUE BRIDGE AUDIT ---
  let computedEv: number | undefined;
  const bridgeErrLines = [marketCapRaw, ...capStructErrLines].filter((x) => x?.hasEvalError);

  if (marketCapVal !== undefined && bridgeErrLines.length === 0) {
    const curOk = checkSameCurrency(
      [marketCapObs, totalDebtRaw, stDebtRaw, ltDebtRaw, preferredRaw, minorityRaw, cashRaw, mktSecRaw, reportedEvRaw],
      "Enterprise Value Bridge",
      warnings,
    );
    if (curOk.ok) {
      const cur = curOk.currency;
      const bridgeRefs: ValuationCellRef[] = [];
      if (marketCapObs?.ref) bridgeRefs.push(marketCapObs.ref);

      evBridge.push({
        label: marketCapDerivedNote ? `Market Cap (${marketCapDerivedNote})` : "Market Capitalization / Equity Value",
        sign: "+",
        value: marketCapVal,
        formattedValue: fmtMoney(marketCapVal, cur),
        sourceLabel: marketCapObs?.label,
        ref: marketCapObs?.ref,
      });

      if (totalDebtRaw) {
        if (totalDebtRaw.ref) bridgeRefs.push(totalDebtRaw.ref);
        evBridge.push({
          label: "Total Debt",
          sign: "+",
          value: debtVal,
          formattedValue: fmtMoney(debtVal, cur),
          sourceLabel: totalDebtRaw.label,
          ref: totalDebtRaw.ref,
        });
      } else {
        const stVal = stDebtRaw ? absClaim(stDebtRaw) : 0;
        const ltVal = ltDebtRaw ? absClaim(ltDebtRaw) : 0;
        if (stDebtRaw && stVal > 0) {
          if (stDebtRaw.ref) bridgeRefs.push(stDebtRaw.ref);
          evBridge.push({
            label: "Short-Term Debt",
            sign: "+",
            value: stVal,
            formattedValue: fmtMoney(stVal, cur),
            sourceLabel: stDebtRaw.label,
            ref: stDebtRaw.ref,
          });
        }
        if (ltDebtRaw && ltVal > 0) {
          if (ltDebtRaw.ref) bridgeRefs.push(ltDebtRaw.ref);
          evBridge.push({
            label: "Long-Term Debt",
            sign: "+",
            value: ltVal,
            formattedValue: fmtMoney(ltVal, cur),
            sourceLabel: ltDebtRaw.label,
            ref: ltDebtRaw.ref,
          });
        }
      }

      if (preferredRaw && prefVal > 0) {
        if (preferredRaw.ref) bridgeRefs.push(preferredRaw.ref);
        evBridge.push({
          label: "Preferred Stock",
          sign: "+",
          value: prefVal,
          formattedValue: fmtMoney(prefVal, cur),
          sourceLabel: preferredRaw.label,
          ref: preferredRaw.ref,
        });
      }

      if (minorityRaw && minVal > 0) {
        if (minorityRaw.ref) bridgeRefs.push(minorityRaw.ref);
        evBridge.push({
          label: "Minority (Noncontrolling) Interest",
          sign: "+",
          value: minVal,
          formattedValue: fmtMoney(minVal, cur),
          sourceLabel: minorityRaw.label,
          ref: minorityRaw.ref,
        });
      }

      if (cashRaw) {
        if (cashRaw.ref) bridgeRefs.push(cashRaw.ref);
        evBridge.push({
          label: "Cash & Cash Equivalents",
          sign: "-",
          value: cashVal,
          formattedValue: fmtMoney(cashVal, cur),
          sourceLabel: cashRaw.label,
          ref: cashRaw.ref,
        });
      }

      if (mktSecRaw && mktVal > 0) {
        if (mktSecRaw.ref) bridgeRefs.push(mktSecRaw.ref);
        evBridge.push({
          label: "Marketable Securities / ST Investments",
          sign: "-",
          value: mktVal,
          formattedValue: fmtMoney(mktVal, cur),
          sourceLabel: mktSecRaw.label,
          ref: mktSecRaw.ref,
        });
      }

      computedEv = marketCapVal + debtVal + prefVal + minVal - totalCash;

      evBridge.push({
        label: "Computed Enterprise Value",
        sign: "=",
        value: computedEv,
        formattedValue: fmtMoney(computedEv, cur),
      });

      if (computedEv < 0) {
        checks.push({
          id: `VAL-${checkSeq++}`,
          kind: "EV_BRIDGE",
          title: "Negative Enterprise Value Alert",
          status: "WARNING",
          severity: "AMBER",
          actual: computedEv,
          formattedActual: fmtMoney(computedEv, cur),
          detail: `Computed EV (${fmtMoney(computedEv, cur)}) is negative because unrestricted cash (${fmtMoney(totalCash, cur)}) exceeds Market Cap + Debt + Preferred + Minority Interest. Verify cash restrictions or distressed net-net valuation.`,
          refs: bridgeRefs,
        });
      }

      if (reportedEvRaw && !reportedEvRaw.hasEvalError) {
        const repEv = reportedEvRaw.valueNum;
        const diff = repEv - computedEv;
        const absDiff = Math.abs(diff);
        const tol = tolFor(computedEv, 0.0025);
        const evRefs = reportedEvRaw.ref ? [...bridgeRefs, reportedEvRaw.ref] : bridgeRefs;
        if (absDiff <= tol) {
          checks.push({
            id: `VAL-${checkSeq++}`,
            kind: "EV_BRIDGE",
            title: "Enterprise Value Bridge Tie-Out",
            status: "PASS",
            severity: "GREEN",
            expected: computedEv,
            actual: repEv,
            variance: diff,
            formattedExpected: fmtMoney(computedEv, cur),
            formattedActual: fmtMoney(repEv, cur),
            detail: `Reported Enterprise Value (${fmtMoney(repEv, cur)}) ties cleanly to EV Bridge (${fmtMoney(computedEv, cur)}; Δ ${fmtMoney(diff, cur)}).`,
            refs: evRefs,
          });
        } else {
          checks.push({
            id: `VAL-${checkSeq++}`,
            kind: "EV_BRIDGE",
            title: "Enterprise Value Bridge Mismatch",
            status: "FAIL",
            severity: "RED",
            expected: computedEv,
            actual: repEv,
            variance: diff,
            formattedExpected: fmtMoney(computedEv, cur),
            formattedActual: fmtMoney(repEv, cur),
            detail: `Reported EV (${fmtMoney(repEv, cur)}) differs from EV Bridge (${fmtMoney(computedEv, cur)}) by ${fmtMoney(diff, cur)} (${computedEv !== 0 ? `${((diff / Math.abs(computedEv)) * 100).toFixed(2)}%` : "N/A"}). Check omitted Debt, Preferred, Minority Interest, or Restricted Cash.`,
            refs: evRefs,
          });
        }
      }
    }
  } else if (bridgeErrLines.length > 0) {
    warnings.push("Skipped Enterprise Value Bridge because one or more EV bridge components contain a formula error.");
  }

  const reportedEvVal = reportedEvRaw && !reportedEvRaw.hasEvalError ? reportedEvRaw.valueNum : undefined;
  const effEv = computedEv ?? reportedEvVal;
  const effEvObs: ValLineObs | undefined = computedEv !== undefined ? marketCapObs : reportedEvRaw;

  // --- 2. TRADING & TRANSACTION MULTIPLES (RT18-05 fail-closed + RT18-12 full currency guards!) ---
  const { obs: revenue } = findCleanOrBlock(
    combinedRaw,
    /^(?:total revenue|revenue|net revenue|total sales|net sales)$/,
    /\b(?:total revenue|net revenue|total sales|net sales|revenue)\b/,
    /\b(cost of|deferred|unearned|growth|per|churn|ev|multiple)\b/,
    false,
    warnings,
    "Revenue",
  );
  const { obs: ebitda } = findCleanOrBlock(
    combinedRaw,
    /^(?:ebitda|adjusted ebitda)$/,
    /\b(?:adjusted )?ebitda\b/,
    /\b(margin|multiple|ratio|leverage|ev|net debt|terminal)\b/,
    false,
    warnings,
    "EBITDA",
  );
  const { obs: ebit } = findCleanOrBlock(
    combinedRaw,
    /^(?:ebit|operating income|operating profit)$/,
    /\b(?:ebit|operating income|operating profit)\b/,
    /\b(ebitda|margin|multiple|ev|before)\b/,
    false,
    warnings,
    "EBIT",
  );
  const { obs: netIncome } = findCleanOrBlock(
    combinedRaw,
    /^(?:net income|net loss|net profit|net earnings)$/,
    /\b(?:net income|net loss)\b/,
    /\b(margin|per share|diluted|basic|before tax|pre tax|continuing|discontinued|comprehensive)\b/,
    false,
    warnings,
    "Net Income",
  );
  const { obs: fcfExplicit } = findCleanOrBlock(
    combinedRaw,
    /^(?:free cash flow|fcf|unlevered free cash flow|levered free cash flow)$/,
    /\b(?:free cash flow|fcf)\b/,
    /\b(margin|yield|conversion|terminal|pv|present value|multiple|forecast|sum)\b/,
    false,
    warnings,
    "Free Cash Flow",
  );
  const { obs: cfo } = findCleanOrBlock(
    combinedRaw,
    /^(?:operating cash flow|net cash (?:provided by|used in) operating activities|cash (?:flow )?from operating activities)$/,
    /\b(?:operating cash flow|cash (?:flow )?from operating|net cash (?:provided by|used in) operating)\b/,
    undefined,
    false,
    warnings,
    "Operating Cash Flow",
  );
  const { obs: capex } = findCleanOrBlock(
    combinedRaw,
    /^(?:total capital expenditures?|capital expenditures?|capex|purchases? of property(?: plant)? and equipment|additions to property(?: plant)? and equipment)$/,
    /\b(?:capital expenditures?|capex|(?:purchases?|additions to) (?:of )?property(?: plant)? and equipment)\b/,
    /\b(proceeds|sale of|disposal)\b/,
    false,
    warnings,
    "CapEx",
  );

  let fcfVal: number | undefined;
  let fcfObs: ValLineObs | undefined;
  if (fcfExplicit) {
    fcfVal = fcfExplicit.valueNum;
    fcfObs = fcfExplicit;
  } else if (cfo && capex) {
    if (checkSameCurrency([cfo, capex], "Free Cash Flow", warnings).ok) {
      fcfVal = cfo.valueNum - Math.abs(capex.valueNum);
      fcfObs = cfo;
    }
  }

  const { obs: repEvRev } = findCleanOrBlock(
    combinedRaw,
    /^(?:ev revenue|ev to revenue|ev sales|ev to sales)$/,
    /\bev (?:to )?(?:revenue|sales)\b/,
    undefined,
    true,
    warnings,
    "Reported EV / Revenue",
  );
  const { obs: repEvEbitda } = findCleanOrBlock(
    combinedRaw,
    /^(?:ev ebitda|ev to ebitda)$/,
    /\bev (?:to )?ebitda\b/,
    /\b(exit|terminal)\b/,
    true,
    warnings,
    "Reported EV / EBITDA",
  );
  const { obs: repEvEbit } = findCleanOrBlock(
    combinedRaw,
    /^(?:ev ebit|ev to ebit)$/,
    /\bev (?:to )?ebit\b/,
    /\bebitda\b/,
    true,
    warnings,
    "Reported EV / EBIT",
  );
  const { obs: repPe } = findCleanOrBlock(
    combinedRaw,
    /^(?:p e|pe|pe ratio|p e ratio|price earnings|price to earnings)$/,
    /\b(?:p e|pe ratio|price (?:to )?earnings)\b/,
    undefined,
    true,
    warnings,
    "Reported P / E",
  );

  const addMultiple = (
    name: string,
    computed: number,
    unit: "x" | "%",
    formulaText: string,
    reportedObs: ValLineObs | undefined,
    rangeCheck?: { warn?: boolean; note: string; denominatorValue?: number },
  ) => {
    const reported = reportedObs
      ? unit === "%"
        ? normalizeRateDecimal(reportedObs, warnings) * 100
        : reportedObs.valueNum
      : undefined;
    let status: ValuationCheckStatus = rangeCheck?.warn ? "WARNING" : "PASS";
    let note = rangeCheck?.note ?? "Recomputed directly from audited financial statements.";
    let variance: number | undefined;

    if (reported !== undefined) {
      variance = reported - computed;
      const tol = unit === "x" ? 0.1 : 0.25;
      if (Math.abs(variance) > tol) {
        status = "FAIL";
        note = `Reported ${unit === "x" ? fmtMult(reported) : `${reported.toFixed(2)}%`} differs from computed ${unit === "x" ? fmtMult(computed) : `${computed.toFixed(2)}%`} by ${variance >= 0 ? "+" : ""}${variance.toFixed(2)}${unit}.`;
        checks.push({
          id: `VAL-${checkSeq++}`,
          kind: "MULTIPLE_TIE",
          title: `${name} Multiple Mismatch`,
          status: "FAIL",
          severity: "RED",
          expected: computed,
          actual: reported,
          variance,
          formattedExpected: unit === "x" ? fmtMult(computed) : `${computed.toFixed(2)}%`,
          formattedActual: unit === "x" ? fmtMult(reported) : `${reported.toFixed(2)}%`,
          detail: note,
          refs: reportedObs?.ref ? [reportedObs.ref] : [],
        });
      } else {
        checks.push({
          id: `VAL-${checkSeq++}`,
          kind: "MULTIPLE_TIE",
          title: `${name} Multiple Tie-Out`,
          status: "PASS",
          severity: "GREEN",
          expected: computed,
          actual: reported,
          variance,
          formattedExpected: unit === "x" ? fmtMult(computed) : `${computed.toFixed(2)}%`,
          formattedActual: unit === "x" ? fmtMult(reported) : `${reported.toFixed(2)}%`,
          detail: `Reported ${name} (${unit === "x" ? fmtMult(reported) : `${reported.toFixed(2)}%`}) ties to computed (${unit === "x" ? fmtMult(computed) : `${computed.toFixed(2)}%`}).`,
          refs: reportedObs?.ref ? [reportedObs.ref] : [],
        });
      }
    }

    multiples.push({
      id: `MULT-${multSeq++}`,
      name,
      unit,
      computed,
      formattedComputed: unit === "x" ? fmtMult(computed) : `${computed.toFixed(2)}%`,
      reported,
      formattedReported: reported !== undefined ? (unit === "x" ? fmtMult(reported) : `${reported.toFixed(2)}%`) : undefined,
      variance,
      status,
      severity: status === "FAIL" ? "RED" : status === "WARNING" ? "AMBER" : "GREEN",
      formulaText,
      note,
      denominatorValue: rangeCheck?.denominatorValue,
    });
  };

  if (effEv !== undefined && effEv > 0 && revenue) {
    if (revenue.valueNum <= 0) {
      warnings.push(`EV / Revenue is non-meaningful because Revenue (${fmtMoney(revenue.valueNum, detectedCurrency)}) <= 0.`);
    } else if (checkSameCurrency([effEvObs, revenue], "EV / Revenue", warnings).ok) {
      const val = effEv / revenue.valueNum;
      addMultiple(
        "EV / Revenue",
        val,
        "x",
        `EV (${fmtMoney(effEv, detectedCurrency)}) / Revenue (${fmtMoney(revenue.valueNum, detectedCurrency)})`,
        repEvRev,
        { warn: val > 20, note: val > 20 ? "High revenue multiple (>20x) — verify growth durability." : "Standard enterprise sales multiple.", denominatorValue: revenue.valueNum },
      );
    }
  }

  if (effEv !== undefined && effEv > 0 && ebitda) {
    if (ebitda.valueNum <= 0) {
      warnings.push(`EV / EBITDA is non-meaningful because EBITDA (${fmtMoney(ebitda.valueNum, detectedCurrency)}) <= 0.`);
    } else if (checkSameCurrency([effEvObs, ebitda], "EV / EBITDA", warnings).ok) {
      const val = effEv / ebitda.valueNum;
      addMultiple(
        "EV / EBITDA",
        val,
        "x",
        `EV (${fmtMoney(effEv, detectedCurrency)}) / EBITDA (${fmtMoney(ebitda.valueNum, detectedCurrency)})`,
        repEvEbitda,
        { warn: val > 25, note: val > 25 ? "Rich valuation multiple (>25x EBITDA) — confirm synergies / growth premium." : "Core institutional buyout & M&A multiple.", denominatorValue: ebitda.valueNum },
      );
    }
  }

  if (effEv !== undefined && effEv > 0 && ebit) {
    if (ebit.valueNum <= 0) {
      warnings.push(`EV / EBIT is non-meaningful because EBIT (${fmtMoney(ebit.valueNum, detectedCurrency)}) <= 0.`);
    } else if (checkSameCurrency([effEvObs, ebit], "EV / EBIT", warnings).ok) {
      const val = effEv / ebit.valueNum;
      addMultiple(
        "EV / EBIT",
        val,
        "x",
        `EV (${fmtMoney(effEv, detectedCurrency)}) / EBIT (${fmtMoney(ebit.valueNum, detectedCurrency)})`,
        repEvEbit,
        { warn: val > 35, note: "Capital-intensity-adjusted enterprise operating multiple.", denominatorValue: ebit.valueNum },
      );
    }
  }

  if (marketCapVal !== undefined && marketCapVal > 0 && netIncome) {
    if (netIncome.valueNum <= 0) {
      warnings.push(`P / E is non-meaningful because Net Income (${fmtMoney(netIncome.valueNum, detectedCurrency)}) <= 0.`);
    } else if (checkSameCurrency([marketCapObs, netIncome], "P / E", warnings).ok) {
      const val = marketCapVal / netIncome.valueNum;
      addMultiple(
        "P / E (Equity / Net Income)",
        val,
        "x",
        `Market Cap (${fmtMoney(marketCapVal, detectedCurrency)}) / Net Income (${fmtMoney(netIncome.valueNum, detectedCurrency)})`,
        repPe,
        { warn: val > 50, note: val > 50 ? "Elevated P/E (>50x) — inspect earnings normalization." : "Equity earnings multiple." },
      );
    }
  }

  // RT18-12: Currency guards on FCF Yield, Unlevered FCF Yield, and Net Debt / EBITDA!
  if (fcfVal !== undefined && marketCapVal !== undefined && marketCapVal > 0) {
    if (checkSameCurrency([fcfObs, marketCapObs], "FCF Yield", warnings).ok) {
      const fcfYieldPct = (fcfVal / marketCapVal) * 100;
      addMultiple(
        "FCF Yield (FCF / Market Cap)",
        fcfYieldPct,
        "%",
        `FCF (${fmtMoney(fcfVal, detectedCurrency)}) / Market Cap (${fmtMoney(marketCapVal, detectedCurrency)})`,
        undefined,
        { warn: fcfYieldPct < 0, note: fcfYieldPct < 0 ? "Negative FCF yield — cash burn relative to equity value." : "Cash return to equity holders." },
      );
    }
  }

  if (fcfVal !== undefined && effEv !== undefined && effEv > 0) {
    if (checkSameCurrency([fcfObs, effEvObs], "Unlevered FCF Yield", warnings).ok) {
      const uFcfYieldPct = (fcfVal / effEv) * 100;
      addMultiple(
        "Unlevered FCF Yield (FCF / EV)",
        uFcfYieldPct,
        "%",
        `FCF (${fmtMoney(fcfVal, detectedCurrency)}) / EV (${fmtMoney(effEv, detectedCurrency)})`,
        undefined,
        { warn: uFcfYieldPct < 0, note: "Enterprise-level free cash flow yield." },
      );
    }
  }

  if (netDebtVal !== undefined && ebitda && ebitda.valueNum > 0) {
    if (checkSameCurrency([...debtObsList, cashRaw, ebitda], "Net Debt / EBITDA", warnings).ok) {
      const lev = netDebtVal / ebitda.valueNum;
      addMultiple(
        "Net Debt / EBITDA",
        lev,
        "x",
        `Net Debt (${fmtMoney(netDebtVal, detectedCurrency)}) / EBITDA (${fmtMoney(ebitda.valueNum, detectedCurrency)})`,
        undefined,
        { warn: lev > 5.0, note: lev > 5.0 ? "High buyout leverage (>5.0x Net Debt/EBITDA)." : lev < 0 ? "Net cash balance sheet." : "Balanced credit leverage." },
      );
    }
  }

  // --- 3. WACC CROSS-CHECK (RT18-03, RT18-05, RT18-12) ---
  const { obs: waccObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:wacc|weighted average cost of capital|discount rate)$/,
    /\b(?:wacc|weighted average cost of capital)\b/,
    /\b(sensitivity|spread|minus)\b/,
    true,
    warnings,
    "WACC",
  );
  const { obs: keObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:cost of equity|ke)$/,
    /\bcost of equity\b/,
    undefined,
    true,
    warnings,
    "Cost of Equity",
  );
  const { obs: kdObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:cost of debt|pre tax cost of debt|after tax cost of debt|kd)$/,
    /\bcost of debt\b/,
    undefined,
    true,
    warnings,
    "Cost of Debt",
  );
  const { obs: taxRateObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:tax rate|effective tax rate|marginal tax rate|statutory tax rate)$/,
    /\btax rate\b/,
    undefined,
    true,
    warnings,
    "Tax Rate",
  );

  const waccReported = waccObs ? normalizeRateDecimal(waccObs, warnings) : undefined;
  let waccComputed: number | undefined;

  if (keObs && kdObs && capStructValid) {
    const ke = normalizeRateDecimal(keObs, warnings);
    const kd = normalizeRateDecimal(kdObs, warnings);
    const isAfterTaxKd = /after tax/.test(kdObs.normLabel);
    const taxRate = taxRateObs ? normalizeRateDecimal(taxRateObs, warnings) : 0;
    if (taxRate < 0 || taxRate > 0.65) {
      warnings.push(`Tax Rate (${fmtPct(taxRate)}) is outside normal corporate range [0%, 65%] — verify WACC tax shield.`);
    }
    const eqForWacc = marketCapVal !== undefined && marketCapVal > 0 ? marketCapVal : undefined;

    if (eqForWacc !== undefined && eqForWacc + debtVal > 0) {
      if (checkSameCurrency([marketCapObs, ...debtObsList], "WACC Weighting", warnings).ok) {
        if (prefVal > 0) {
          warnings.push(
            `Preferred Stock (${fmtMoney(prefVal, detectedCurrency)}) is present — 2-component WACC cross-check uses Equity & Debt weights only (verify Cost of Preferred separately).`,
          );
        }
        const eWeight = eqForWacc / (eqForWacc + debtVal);
        const dWeight = debtVal / (eqForWacc + debtVal);
        const kdAfter = isAfterTaxKd ? kd : kd * (1 - Math.max(0, Math.min(1, taxRate)));
        waccComputed = ke * eWeight + kdAfter * dWeight;

        const wRefs = [waccObs?.ref, keObs.ref, kdObs.ref, taxRateObs?.ref].filter((r): r is ValuationCellRef => Boolean(r));
        if (waccReported !== undefined) {
          const diff = waccReported - waccComputed;
          const absBps = Math.abs(diff) * 10_000;
          const status: ValuationCheckStatus = absBps <= 5 ? "PASS" : absBps <= 25 ? "WARNING" : "FAIL";
          checks.push({
            id: `VAL-${checkSeq++}`,
            kind: "WACC_TIE",
            title: status === "PASS" ? "WACC Weighting Tie-Out" : "WACC Weighting Discrepancy",
            status,
            severity: status === "FAIL" ? "RED" : status === "WARNING" ? "AMBER" : "GREEN",
            expected: waccComputed,
            actual: waccReported,
            variance: diff,
            formattedExpected: fmtPct(waccComputed),
            formattedActual: fmtPct(waccReported),
            detail: `Reported WACC (${fmtPct(waccReported)}) vs recomputed Ke×${(eWeight * 100).toFixed(1)}% + Kd${isAfterTaxKd ? "" : "×(1-t)"}×${(dWeight * 100).toFixed(1)}% = ${fmtPct(waccComputed)} (Δ ${absBps.toFixed(1)} bps).`,
            refs: wRefs,
          });
        }
      }
    }
  }

  const effWacc = waccReported ?? waccComputed;
  if (effWacc !== undefined && (effWacc < 0.03 || effWacc > 0.30)) {
    checks.push({
      id: `VAL-${checkSeq++}`,
      kind: "WACC_TIE",
      title: "WACC Reasonableness Guard",
      status: "WARNING",
      severity: "AMBER",
      actual: effWacc,
      formattedActual: fmtPct(effWacc),
      detail: `Discount rate / WACC (${fmtPct(effWacc)}) lies outside institutional corporate range [3.0%, 30.0%]. Verify risk-free rate, beta, and decimal vs % scaling.`,
      refs: waccObs?.ref ? [waccObs.ref] : [],
    });
  }

  // --- 4. DCF & GORDON GROWTH TERMINAL VALUE AUDIT (RT18-05 fail-closed!) ---
  const { obs: gObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:terminal growth rate|terminal growth|perpetuity growth rate|perpetuity growth|long term growth rate|ltgr)$/,
    /\b(?:terminal|perpetuity|long term) growth(?: rate)?\b/,
    undefined,
    true,
    warnings,
    "Terminal Growth Rate",
  );
  const { obs: tvObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:terminal value|undiscounted terminal value)$/,
    /\bterminal value\b/,
    /\b(pv of|present value|discounted|share of|percent|pct|%)\b/,
    true,
    warnings,
    "Terminal Value",
  );
  const { obs: pvTvObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:pv of terminal value|present value of terminal value|discounted terminal value)$/,
    /\b(?:pv of|present value of|discounted) terminal value\b/,
    undefined,
    true,
    warnings,
    "PV of Terminal Value",
  );
  const { obs: pvFcfObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:pv of forecast fcf|pv of free cash flows?|present value of (?:forecast )?(?:fcf|cash flows?)|sum of pv of (?:fcf|cash flows?)|pv of projected (?:fcf|cash flows?))$/,
    /\b(?:pv|present value) of (?:forecast |projected |explicit )?(?:fcf|free cash flows?|cash flows?)\b/,
    /\bterminal\b/,
    true,
    warnings,
    "PV of Forecast FCF",
  );
  const { obs: impliedEvObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:implied enterprise value|dcf enterprise value|dcf implied ev|implied ev)$/,
    /\b(?:implied|dcf) (?:enterprise value|ev)\b/,
    /\b(equity|share price|multiple)\b/,
    true,
    warnings,
    "Implied Enterprise Value",
  );
  const { obs: impliedEqObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:implied equity value|dcf equity value)$/,
    /\b(?:implied|dcf) equity value\b/,
    /\b(per share|share price)\b/,
    true,
    warnings,
    "Implied Equity Value",
  );
  const { obs: termFcfObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:terminal fcf|terminal year fcf|terminal free cash flow|final year fcf|year 5 fcf)$/,
    /\b(?:terminal(?: year)?|final year) (?:fcf|free cash flow)\b/,
    /\b(pv|present value|growth)\b/,
    true,
    warnings,
    "Terminal FCF",
  );
  const { obs: termEbitdaObs } = findCleanOrBlock(
    combinedRaw,
    /^(?:terminal ebitda|terminal year ebitda|final year ebitda)$/,
    /\b(?:terminal(?: year)?|final year) ebitda\b/,
    /\b(multiple|margin)\b/,
    true,
    warnings,
    "Terminal EBITDA",
  );

  const terminalGrowth = gObs ? normalizeRateDecimal(gObs, warnings) : undefined;
  let terminalValueComputed: number | undefined;
  let tvShareOfEvPct: number | undefined;
  let impliedSharePrice: number | undefined;
  let upsidePct: number | undefined;

  if (terminalGrowth !== undefined && effWacc !== undefined) {
    const gRefs = [gObs?.ref, waccObs?.ref].filter((r): r is ValuationCellRef => Boolean(r));
    if (terminalGrowth >= effWacc) {
      checks.push({
        id: `VAL-${checkSeq++}`,
        kind: "GORDON_GROWTH",
        title: "Gordon Growth Singularity (g >= WACC)",
        status: "FAIL",
        severity: "RED",
        expected: effWacc,
        actual: terminalGrowth,
        formattedExpected: `< ${fmtPct(effWacc)}`,
        formattedActual: fmtPct(terminalGrowth),
        detail: `Terminal growth rate (${fmtPct(terminalGrowth)}) >= WACC (${fmtPct(effWacc)}): Gordon Growth denominator (WACC - g) <= 0 causes an invalid infinite or negative Terminal Value!`,
        refs: gRefs,
      });
    } else {
      if (terminalGrowth > 0.05 || terminalGrowth < -0.02) {
        checks.push({
          id: `VAL-${checkSeq++}`,
          kind: "GORDON_GROWTH",
          title: "Aggressive Perpetual Growth Rate",
          status: "WARNING",
          severity: "AMBER",
          actual: terminalGrowth,
          formattedActual: fmtPct(terminalGrowth),
          detail: `Terminal growth rate (${fmtPct(terminalGrowth)}) is outside long-run nominal GDP norms [-2.0%, 5.0%].`,
          refs: gRefs,
        });
      }

      if (termFcfObs && termFcfObs.valueNum > 0) {
        const tvGrown = (termFcfObs.valueNum * (1 + terminalGrowth)) / (effWacc - terminalGrowth);
        terminalValueComputed = tvGrown;
        if (tvObs && checkSameCurrency([tvObs, termFcfObs], "Gordon Growth Terminal Value", warnings).ok) {
          const tvUngrown = termFcfObs.valueNum / (effWacc - terminalGrowth);
          const diffGrown = tvObs.valueNum - tvGrown;
          const diffUngrown = tvObs.valueNum - tvUngrown;
          const tol = tolFor(tvGrown, 0.005);
          const tvRefs = [tvObs.ref, termFcfObs.ref, ...gRefs].filter((r): r is ValuationCellRef => Boolean(r));
          if (Math.abs(diffGrown) <= tol) {
            checks.push({
              id: `VAL-${checkSeq++}`,
              kind: "GORDON_GROWTH",
              title: "Gordon Growth Terminal Value Tie-Out",
              status: "PASS",
              severity: "GREEN",
              expected: tvGrown,
              actual: tvObs.valueNum,
              variance: diffGrown,
              formattedExpected: fmtMoney(tvGrown, detectedCurrency),
              formattedActual: fmtMoney(tvObs.valueNum, detectedCurrency),
              detail: `Reported Terminal Value (${fmtMoney(tvObs.valueNum, detectedCurrency)}) matches FCF×(1+g)/(WACC-g) = ${fmtMoney(tvGrown, detectedCurrency)}.`,
              refs: tvRefs,
            });
          } else if (Math.abs(diffUngrown) <= tol) {
            checks.push({
              id: `VAL-${checkSeq++}`,
              kind: "GORDON_GROWTH",
              title: "Gordon Growth Missing (1+g) Growth Factor",
              status: "WARNING",
              severity: "AMBER",
              expected: tvGrown,
              actual: tvObs.valueNum,
              variance: diffGrown,
              formattedExpected: fmtMoney(tvGrown, detectedCurrency),
              formattedActual: fmtMoney(tvObs.valueNum, detectedCurrency),
              detail: `Reported Terminal Value (${fmtMoney(tvObs.valueNum, detectedCurrency)}) equals FCF/(WACC-g) without the (1+g) numerator — confirm whether Terminal FCF is already Year N+1.`,
              refs: tvRefs,
            });
          } else {
            checks.push({
              id: `VAL-${checkSeq++}`,
              kind: "GORDON_GROWTH",
              title: "Gordon Growth Terminal Value Mismatch",
              status: "FAIL",
              severity: "RED",
              expected: tvGrown,
              actual: tvObs.valueNum,
              variance: diffGrown,
              formattedExpected: fmtMoney(tvGrown, detectedCurrency),
              formattedActual: fmtMoney(tvObs.valueNum, detectedCurrency),
              detail: `Reported Terminal Value (${fmtMoney(tvObs.valueNum, detectedCurrency)}) deviates from FCF×(1+g)/(WACC-g) (${fmtMoney(tvGrown, detectedCurrency)}) by ${fmtMoney(diffGrown, detectedCurrency)}.`,
              refs: tvRefs,
            });
          }
        }
      }
    }
  }

  // Implied Exit EBITDA Multiple cross-check (RT18-12 currency guarded!)
  const tvEff = tvObs?.valueNum ?? terminalValueComputed;
  const tvCurrencyObs = tvObs ?? termFcfObs;
  const exitEbitda = termEbitdaObs ?? ebitda;
  if (tvEff !== undefined && tvEff > 0 && exitEbitda && exitEbitda.valueNum > 0) {
    if (checkSameCurrency([tvCurrencyObs, exitEbitda], "Implied Exit EV / EBITDA", warnings).ok) {
      const exitMult = tvEff / exitEbitda.valueNum;
      addMultiple(
        "Implied Exit EV / EBITDA",
        exitMult,
        "x",
        `Terminal Value (${fmtMoney(tvEff, detectedCurrency)}) / ${termEbitdaObs ? "Terminal" : "LTM"} EBITDA (${fmtMoney(exitEbitda.valueNum, detectedCurrency)})`,
        undefined,
        {
          warn: exitMult > 25 || exitMult < 2,
          note:
            exitMult > 25
              ? "Implied exit multiple >25x EBITDA — aggressive perpetuity assumption."
              : exitMult < 2
                ? "Implied exit multiple <2x EBITDA — verify terminal FCF / WACC."
                : "Implied exit multiple sits within institutional LBO/M&A norms.",
        },
      );
    }
  }

  const dcfImpliedEv =
    impliedEvObs?.valueNum ??
    (pvFcfObs && pvTvObs ? pvFcfObs.valueNum + pvTvObs.valueNum : undefined);

  if (pvFcfObs && pvTvObs && impliedEvObs) {
    if (checkSameCurrency([pvFcfObs, pvTvObs, impliedEvObs], "DCF Implied EV Sum-of-Parts", warnings).ok) {
      const sumEv = pvFcfObs.valueNum + pvTvObs.valueNum;
      const diff = impliedEvObs.valueNum - sumEv;
      const tol = tolFor(sumEv, 0.0025);
      const sRefs = [pvFcfObs.ref, pvTvObs.ref, impliedEvObs.ref].filter((r): r is ValuationCellRef => Boolean(r));
      checks.push({
        id: `VAL-${checkSeq++}`,
        kind: "EV_BRIDGE",
        title: Math.abs(diff) <= tol ? "DCF Implied EV Sum-of-Parts Tie" : "DCF Implied EV Sum-of-Parts Mismatch",
        status: Math.abs(diff) <= tol ? "PASS" : "FAIL",
        severity: Math.abs(diff) <= tol ? "GREEN" : "RED",
        expected: sumEv,
        actual: impliedEvObs.valueNum,
        variance: diff,
        formattedExpected: fmtMoney(sumEv, detectedCurrency),
        formattedActual: fmtMoney(impliedEvObs.valueNum, detectedCurrency),
        detail:
          Math.abs(diff) <= tol
            ? `Implied EV (${fmtMoney(impliedEvObs.valueNum, detectedCurrency)}) ties to PV(FCF) + PV(TV) (${fmtMoney(sumEv, detectedCurrency)}).`
            : `Implied EV (${fmtMoney(impliedEvObs.valueNum, detectedCurrency)}) differs from PV(FCF) + PV(TV) (${fmtMoney(sumEv, detectedCurrency)}) by ${fmtMoney(diff, detectedCurrency)}.`,
        refs: sRefs,
      });
    }
  }

  if (pvTvObs && dcfImpliedEv !== undefined && dcfImpliedEv > 0) {
    tvShareOfEvPct = (pvTvObs.valueNum / dcfImpliedEv) * 100;
    const status: ValuationCheckStatus = tvShareOfEvPct > 95 ? "FAIL" : tvShareOfEvPct > 80 ? "WARNING" : "PASS";
    checks.push({
      id: `VAL-${checkSeq++}`,
      kind: "TV_CONCENTRATION",
      title: "Terminal Value % of Implied EV",
      status,
      severity: status === "FAIL" ? "RED" : status === "WARNING" ? "AMBER" : "GREEN",
      actual: tvShareOfEvPct,
      formattedActual: `${tvShareOfEvPct.toFixed(1)}%`,
      detail:
        status === "FAIL"
          ? `PV(Terminal Value) accounts for ${tvShareOfEvPct.toFixed(1)}% of Implied EV (>95%) — valuation is almost entirely perpetuity-driven and highly sensitive to WACC/g.`
          : status === "WARNING"
            ? `PV(Terminal Value) is ${tvShareOfEvPct.toFixed(1)}% of Implied EV (>80%) — run WACC vs g sensitivity stress tests.`
            : `PV(Terminal Value) is ${tvShareOfEvPct.toFixed(1)}% of Implied EV (balanced explicit vs terminal weight).`,
      refs: [pvTvObs.ref, impliedEvObs?.ref].filter((r): r is ValuationCellRef => Boolean(r)),
    });
  }

  // RT18-01: Implied Equity Value = Implied EV - Debt - Preferred Stock - Minority Interest + Cash!
  const dcfImpliedEquity =
    impliedEqObs?.valueNum ??
    (dcfImpliedEv !== undefined && capStructValid && netDebtVal !== undefined
      ? dcfImpliedEv - netDebtVal - prefVal - minVal
      : undefined);

  if (dcfImpliedEquity !== undefined && effectiveShares !== undefined && effectiveShares > 0) {
    impliedSharePrice = dcfImpliedEquity / effectiveShares;
    if (sharePrice && sharePrice.valueNum > 0) {
      upsidePct = ((impliedSharePrice - sharePrice.valueNum) / sharePrice.valueNum) * 100;
    }
    const pStatus: ValuationCheckStatus = impliedSharePrice <= 0 ? "WARNING" : "PASS";
    checks.push({
      id: `VAL-${checkSeq++}`,
      kind: "DCF_IMPLIED_PRICE",
      title: "DCF Implied Share Price",
      status: pStatus,
      severity: pStatus === "WARNING" ? "AMBER" : "GREEN",
      expected: sharePrice?.valueNum,
      actual: impliedSharePrice,
      formattedExpected: sharePrice ? `${fmtMoney(sharePrice.valueNum, detectedCurrency)}/sh` : undefined,
      formattedActual: `${fmtMoney(impliedSharePrice, detectedCurrency)}/sh`,
      detail: `DCF Implied Equity Value (${fmtMoney(dcfImpliedEquity, detectedCurrency)}) / ${effectiveShares.toLocaleString("en-US")} diluted shares = ${fmtMoney(impliedSharePrice, detectedCurrency)}/sh${upsidePct !== undefined ? ` (${upsidePct >= 0 ? "+" : ""}${upsidePct.toFixed(1)}% vs current ${fmtMoney(sharePrice!.valueNum, detectedCurrency)}/sh)` : ""}.`,
      refs: [impliedEqObs?.ref, dilutedShares?.ref, sharePrice?.ref].filter((r): r is ValuationCellRef => Boolean(r)),
    });
  }

  const hasDcf =
    waccReported !== undefined ||
    waccComputed !== undefined ||
    terminalGrowth !== undefined ||
    tvObs !== undefined ||
    pvTvObs !== undefined ||
    pvFcfObs !== undefined ||
    dcfImpliedEv !== undefined ||
    impliedSharePrice !== undefined;

  const dcfSummary: DcfAuditSummary | undefined = hasDcf
    ? {
        waccReported,
        waccComputed,
        terminalGrowth,
        terminalValueReported: tvObs?.valueNum,
        terminalValueComputed,
        pvTerminalValue: pvTvObs?.valueNum,
        pvForecastFcf: pvFcfObs?.valueNum,
        impliedEnterpriseValue: dcfImpliedEv,
        impliedEquityValue: dcfImpliedEquity,
        tvShareOfEvPct,
        impliedSharePrice,
        currentSharePrice: sharePrice?.valueNum,
        upsidePct,
      }
    : undefined;

  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const passCount = checks.filter((c) => c.status === "PASS").length;
  const overallStatus: ValuationAuditReport["overallStatus"] =
    failCount > 0
      ? "FAIL"
      : warningCount > 0
        ? "WARNING"
        : passCount > 0 || multiples.length > 0 || evBridge.length > 0
          ? "PASS"
          : "INCOMPLETE";

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    periodEvaluated: pLabel,
    availablePeriods,
    currency: detectedCurrency,
    overallStatus,
    computedEv,
    reportedEv: reportedEvVal,
    evBridge,
    multiples,
    checks,
    dcfSummary,
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

/** RT18-11: Escape Markdown pipes (`|`) and strip newlines (`\r`/`\n`) to prevent Markdown table injection! */
function mdCell(s: string): string {
  return s.replace(/[\r\n]+/g, " ").replace(/\|/g, "\\|").trim();
}

export function buildValuationMemoMarkdown(
  report: ValuationAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [
    `# Crossfoot DCF, EV Bridge & Valuation Audit Memo`,
    ``,
    `- **Engine:** Crossfoot v${CROSSFOOT_VERSION}`,
    `- **Source:** ${mdCell(report.sourceName)}`,
    `- **Period Evaluated:** ${mdCell(report.periodEvaluated)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} PASS · ${report.warningCount} WARNING · ${report.failCount} FAIL)`,
  ];
  if (engagement?.clientName) lines.push(`- **Client / Deal:** ${mdCell(engagement.clientName)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  lines.push(``);

  if (report.evBridge.length > 0) {
    lines.push(`## Enterprise Value Bridge`, ``, `| Sign | Component | Amount |`, `| :---: | --- | ---: |`);
    for (const b of report.evBridge) {
      lines.push(`| ${b.sign} | ${mdCell(b.label)} | ${mdCell(b.formattedValue)} |`);
    }
    lines.push(``);
  }

  if (report.multiples.length > 0) {
    lines.push(`## Trading & Deal Multiples`, ``, `| Multiple | Computed | Reported | Status | Formula |`, `| --- | ---: | ---: | :---: | --- |`);
    for (const m of report.multiples) {
      lines.push(`| ${mdCell(m.name)} | ${mdCell(m.formattedComputed)} | ${mdCell(m.formattedReported ?? "—")} | ${m.status} | ${mdCell(m.formulaText)} |`);
    }
    lines.push(``);
  }

  if (report.checks.length > 0) {
    lines.push(`## Valuation & DCF Audit Checks`, ``, `| ID | Check | Status | Detail |`, `| --- | --- | :---: | --- |`);
    for (const c of report.checks) {
      lines.push(`| ${mdCell(c.id)} | ${mdCell(c.title)} | **${c.status}** | ${mdCell(c.detail)} |`);
    }
    lines.push(``);
  }

  if (report.warnings.length > 0) {
    lines.push(`## Warnings`, ``);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
    lines.push(``);
  }
  return lines.join("\n");
}
