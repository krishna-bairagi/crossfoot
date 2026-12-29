/**
 * Crossfoot v5.2.0 — Institutional ASC 205-20 / ASC 360-10-45 / IFRS 5 Discontinued Operations,
 * Assets & Liabilities Held for Sale (HFS) Valuation (Lower of Carrying Value or Fair Value Less Costs to Sell)
 * & Carve-Out Disposal Gain/Loss Audit Engine!
 *
 * Audits FIVE deterministic ASC 205-20 / IFRS 5 institutional proofs:
 *  1. `DISC_OPS_INCOME_BRIDGE`:
 *     - Income from Continuing Operations + Discontinued Operations (Net of Tax) === Consolidated Net Income
 *     - Pre-Tax Discontinued Operations + Pre-Tax Gain/(Loss) on Disposal − Tax Expense/(Benefit) === Discontinued Operations (Net of Tax)
 *     - Basic & Diluted EPS Additivity: Continuing Ops EPS + Discontinued Ops EPS === Consolidated Total EPS!
 *  2. `DISC_OPS_HFS_PROOF`:
 *     - Total Assets Held for Sale − Total Liabilities Held for Sale === Net Assets Held for Sale (Disposal Group)
 *     - Fair Value − Estimated Costs to Sell === Fair Value Less Costs to Sell (FVLCTS)
 *     - ASC 360-10-35-43 / IFRS 5.15 Lower-of-Carrying-or-FVLCTS Proof:
 *       Expected HFS Carrying Value === min(Pre-Write-Down Carrying Value, FVLCTS) — catches missing write-downs AND illegal write-ups!
 *  3. `DISC_OPS_DISPOSAL_GAIN_PROOF`:
 *     - Gross Sale Proceeds − Transaction / Selling Costs − Net Carrying Value Disposed + CTA Reclassified === Pre-Tax Gain/(Loss) on Disposal!
 *  4. `DISC_OPS_QUALITY_WATCH`:
 *     - Material Earnings-Mix Watch (WARNING) when |Discontinued Operations, Net of Tax| > 25% of |Consolidated Net Income|!
 *  5. `DISC_OPS_EVAL_ERROR`: Formula error detection on any Discontinued Ops / HFS cell.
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

export type DiscOpsCheckKind =
  | "DISC_OPS_INCOME_BRIDGE"
  | "DISC_OPS_HFS_PROOF"
  | "DISC_OPS_DISPOSAL_GAIN_PROOF"
  | "DISC_OPS_QUALITY_WATCH"
  | "DISC_OPS_EVAL_ERROR";

export interface DiscOpsCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface DiscOpsAuditCheck {
  id: string;
  kind: DiscOpsCheckKind;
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
  refs: DiscOpsCellRef[];
}

export interface DiscOpsPeriodSnapshot {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  // Income & EPS Bridge
  continuingIncome?: number;
  discOpsPreTax?: number;
  disposalGainPreTax?: number;
  discOpsTax?: number;
  discOpsNet?: number;
  consolidatedNetIncome?: number;
  basicEpsCont?: number;
  basicEpsDisc?: number;
  basicEpsTotal?: number;
  dilutedEpsCont?: number;
  dilutedEpsDisc?: number;
  dilutedEpsTotal?: number;
  // HFS Disposal Group & FVLCTS
  hfsAssetsTotal?: number;
  hfsLiabilitiesTotal?: number;
  hfsNetAssets?: number;
  hfsPreWriteDownCv?: number;
  hfsImpairment?: number;
  hfsRecovery?: number;
  hfsFairValue?: number;
  hfsCostsToSell?: number;
  hfsFvlcts?: number;
  hfsReportedCv?: number;
  // Divestiture Disposal Gain/Loss
  saleProceeds?: number;
  disposalSellingCosts?: number;
  disposedNetAssetsCv?: number;
  ctaReclassified?: number;
  refs: DiscOpsCellRef[];
}

export interface DiscOpsAuditMetrics {
  standardLabel: string;
  periodCount: number;
  hasIncomeBridge: boolean;
  hasHfsValuation: boolean;
  hasDisposalGain: boolean;
  latestDiscOpsNet?: number;
  latestDiscOpsNetCurrency?: string;
  latestHfsNetAssets?: number;
  latestHfsNetAssetsCurrency?: string;
  latestDisposalGainPreTax?: number;
  latestDisposalGainCurrency?: string;
}

export interface DiscOpsAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: DiscOpsAuditMetrics;
  schedule: DiscOpsPeriodSnapshot[];
  checks: DiscOpsAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface DiscOpsAuditOptions {
  materiality?: number;
}

type DiscOpsKey =
  | "CONT_INCOME"
  | "DISC_PRETAX"
  | "DISPOSAL_GAIN_PRETAX"
  | "DISPOSAL_GAIN_NET"
  | "DISC_TAX"
  | "DISC_NET"
  | "CONSOL_NI"
  | "BASIC_EPS_CONT"
  | "BASIC_EPS_DISC"
  | "BASIC_EPS_TOTAL"
  | "DILUTED_EPS_CONT"
  | "DILUTED_EPS_DISC"
  | "DILUTED_EPS_TOTAL"
  | "HFS_ASSETS"
  | "HFS_LIABILITIES"
  | "HFS_NET_ASSETS"
  | "HFS_PRE_WD_CV"
  | "HFS_IMPAIRMENT"
  | "HFS_RECOVERY"
  | "HFS_FAIR_VALUE"
  | "HFS_COSTS_TO_SELL"
  | "HFS_FVLCTS"
  | "HFS_REPORTED_CV"
  | "SALE_PROCEEDS"
  | "DISPOSAL_COSTS"
  | "DISPOSED_NET_ASSETS"
  | "CTA_RECLASSIFIED";

const PER_SHARE_DISC_KEYS = new Set<DiscOpsKey>([
  "BASIC_EPS_CONT",
  "BASIC_EPS_DISC",
  "BASIC_EPS_TOTAL",
  "DILUTED_EPS_CONT",
  "DILUTED_EPS_DISC",
  "DILUTED_EPS_TOTAL",
]);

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

function fmtEps(val: number, ccy: string): string {
  const sym = currencySymbol(ccy);
  const sign = val < 0 ? "-" : "";
  return `${sign}${sym}${Math.abs(val).toFixed(2)}`;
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

// RT42-10: Full RT34-13 Excel error regex + rawType === "error" detection!
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|NULL!|CALC!|SPILL!|ERROR!|GETTING_DATA|BLOCKED!|CONNECT!|UNKNOWN!|FIELD!)$/i;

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
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4]\s*['’-]?\d{2,4}|[1-4]q\s*\d{2,4}|ytd|ltm|current\s+period|prior\s+period)$/i.test(t)) {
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

function classifyDiscOpsLabel(label: string): DiscOpsKey | null {
  const l = label.toLowerCase().trim();
  if (!l || /%|\b(?:margin|ratio|pct|percent|tax\s+rate|effective\s+rate)\b/i.test(l)) return null;

  // 1. Per-Share EPS Lines (check BEFORE dollar income lines!)
  const isEps = /\b(?:eps|earnings\s+per\s+share|loss\s+per\s+share|per\s+common\s+share)\b/i.test(l);
  if (isEps) {
    const isBasic = /\bbasic\b/i.test(l);
    const isDiluted = /\bdiluted\b/i.test(l);
    if (/\bcontinuing\b/i.test(l)) {
      if (isDiluted) return "DILUTED_EPS_CONT";
      if (isBasic) return "BASIC_EPS_CONT";
    }
    if (/\bdiscontinued\b/i.test(l)) {
      if (isDiluted) return "DILUTED_EPS_DISC";
      if (isBasic) return "BASIC_EPS_DISC";
    }
    if (/\b(?:total|consolidated|net\s+income)\b/i.test(l) || /^(?:basic|diluted)\s+eps$/i.test(l)) {
      if (isDiluted) return "DILUTED_EPS_TOTAL";
      if (isBasic) return "BASIC_EPS_TOTAL";
    }
    return null;
  }

  // 2. Divestiture / Disposal Gain-Loss Components (check BEFORE generic pre-tax/net discontinued ops!)
  if (/\b(?:gross\s+)?(?:sale|disposal|divestiture|cash)\s+proceeds\b|\bproceeds\s+from\s+(?:sale|disposal|divestiture)\b/i.test(l)) {
    return "SALE_PROCEEDS";
  }
  if (/\b(?:transaction|selling|disposal)\s+costs?\b/i.test(l) && !/\bfair\s+value\b|\bestimated\s+costs?\s+to\s+sell\b/i.test(l)) {
    return "DISPOSAL_COSTS";
  }
  if (/\b(?:net\s+)?carrying\s+(?:value|amount)\s+of\s+(?:net\s+)?(?:assets?\s*(?:\/|\()?liabilities?\)?\s+|assets?\s+)?disposed\b|\bnet\s+assets?\s*(?:\/|\()?liabilities?\)?\s+disposed\b|\bnet\s+assets?\s+disposed\b/i.test(l)) {
    return "DISPOSED_NET_ASSETS";
  }
  // RT42-09: Require explicit reclassification/release/recycling wording so ordinary Balance Sheet AOCI CTA never steals CTA_RECLASSIFIED!
  if (
    /\b(?:cumulative\s+translation\s+adjustment|\bcta\b)\b/i.test(l) &&
    /\b(?:reclassif(?:ied|ication)|releas(?:ed|e)|recycl(?:ed|ing)|from\s+aoci|to\s+earnings|on\s+(?:disposal|sale|divestiture))\b/i.test(l)
  ) {
    return "CTA_RECLASSIFIED";
  }
  if (/\b(?:gain|loss)\s*(?:\(loss\)|\/\(loss\)|\/\(gain\))?\s+on\s+(?:disposal|sale|divestiture)\b/i.test(l)) {
    // RT42-08: Separate net-of-tax disposal gain/loss so it NEVER steals DISC_NET!
    if (/\bnet\s+of\s+tax\b/i.test(l)) return "DISPOSAL_GAIN_NET";
    return "DISPOSAL_GAIN_PRETAX";
  }

  // 3. Discontinued Operations Income Bridge
  if (/\b(?:income|earnings|loss)\s*(?:\(loss\)|\/\(loss\))?\s+from\s+continuing\s+operations\b/i.test(l) && !/\bbefore\s+(?:income\s+)?tax|\bpre[\s-]*tax\b/i.test(l)) {
    return "CONT_INCOME";
  }
  // RT42-08: Support "(provision) benefit", "benefit (expense)", "benefit (provision)", "expense (benefit)"
  if (
    /\b(?:income\s+)?tax\s+(?:\(?(?:expense|benefit|provision)\)?(?:\s*\/?\s*\(?(?:expense|benefit|provision)\)?)?)\s+(?:on|from|related\s+to|of)\s+discontinued\b|\bdiscontinued\s+operations?\s+(?:income\s+)?tax\b/i.test(
      l,
    )
  ) {
    return "DISC_TAX";
  }
  // RT42-08: Support "before income taxes" BOTH before and after "from discontinued operations", plus "earnings"!
  if (
    /\b(?:pre[\s-]*tax\s+(?:income|earnings|loss)(?:\s*\(loss\)|\/\(loss\))?\s+from\s+discontinued|(?:income|earnings|loss)(?:\s*\(loss\)|\/\(loss\))?\s+before\s+(?:income\s+)?tax(?:es)?\s+from\s+discontinued|(?:income|earnings|loss)(?:\s*\(loss\)|\/\(loss\))?\s+from\s+discontinued\s+operations?.*\b(?:before\s+(?:income\s+)?tax(?:es)?|pre[\s-]*tax))\b/i.test(
      l,
    )
  ) {
    return "DISC_PRETAX";
  }
  if (
    (/\b(?:income|earnings|loss)\s*(?:\(loss\)|\/\(loss\))?\s+from\s+discontinued\s+operations?\b|\bdiscontinued\s+operations?,?\s+net\s+of\s+tax\b/i.test(l)) &&
    !/\b(?:assets?|liabilities?|disposal\s+group)\b/i.test(l)
  ) {
    return "DISC_NET";
  }
  // RT42-08: Allow trailing scale parentheticals like "($M)", "(in millions)" and slash form "Net earnings/(loss)"!
  const lNoUnit = l.replace(/\s*\(\s*(?:usd|eur|gbp|cad|aud|chf|\$|€|£)?\s*(?:in\s+)?(?:millions?|billions?|thousands?|m|mn|b|bn|k|000s?)\s*\)\s*$/i, "").trim();
  if (/^(?:total\s+|consolidated\s+)?net\s+(?:income|earnings|loss)(?:\s*\/?\s*\((?:loss|income)\))?$/i.test(lNoUnit)) {
    return "CONSOL_NI";
  }

  // 4. Held-for-Sale (HFS) Disposal Group & FVLCTS Valuation
  if (/\bfair\s+value\s+less\s+costs?\s+to\s+sell\b|\bfvlcts\b/i.test(l)) return "HFS_FVLCTS";
  if (/\b(?:estimated\s+)?costs?\s+to\s+sell\b/i.test(l)) return "HFS_COSTS_TO_SELL";
  // RT42-08: Support "Carrying value of assets held for sale before write-down" as well as "Pre-write-down carrying value"!
  if (
    /\b(?:pre[\s-]*write[\s-]*down|pre[\s-]*impairment|historical|prior)\s+carrying\s+(?:value|amount)\b|\bcarrying\s+(?:value|amount)\b.*\b(?:before|prior\s+to)\s+(?:hfs\s+|held[\s-]*for[\s-]*sale\s+)?(?:write[\s-]*down|impairment|valuation\s+allowance)\b/i.test(
      l,
    )
  ) {
    return "HFS_PRE_WD_CV";
  }
  // RT42-04: Dedicated HFS impairment recovery / reversal classification!
  if (
    /\b(?:reversal|recovery)\s+of\s+(?:prior\s+)?(?:hfs|held[\s-]*for[\s-]*sale|disposal\s+group)?\s*(?:impairment|write[\s-]*down|valuation\s+allowance)\b|\b(?:hfs|held[\s-]*for[\s-]*sale|disposal\s+group)\s+(?:impairment\s+|write[\s-]*down\s+)?(?:reversal|recovery)\b/i.test(
      l,
    )
  ) {
    return "HFS_RECOVERY";
  }
  // RT42-08: Support both "of" and "on" ("Impairment of assets held for sale", "Write-down of disposal group held for sale")!
  if (
    /\b(?:hfs|held[\s-]*for[\s-]*sale|disposal\s+group)\s+(?:valuation\s+allowance|impairment|write[\s-]*down)\b|\b(?:valuation\s+allowance|impairment(?:\s+loss)?|write[\s-]*down)\s+(?:on|of|for)\s+(?:(?:assets?|disposal\s+group)\s+(?:classified\s+as\s+)?)?held\s+for\s+sale\b|\bwrite[\s-]*down\s+of\s+disposal\s+group\b/i.test(
      l,
    )
  ) {
    return "HFS_IMPAIRMENT";
  }
  if (/\bfair\s+value\s+of\s+(?:disposal\s+group|assets?\s+held\s+for\s+sale|hfs)\b|\b(?:disposal\s+group|hfs)\s+fair\s+value\b/i.test(l)) {
    return "HFS_FAIR_VALUE";
  }
  if (/\b(?:reported|ending|adjusted|net)\s+(?:hfs|held[\s-]*for[\s-]*sale)\s+carrying\s+(?:value|amount)\b|\bcarrying\s+(?:value|amount)\s+(?:of\s+)?(?:disposal\s+group|assets?\s+held\s+for\s+sale)\b/i.test(l)) {
    return "HFS_REPORTED_CV";
  }
  if (/\bnet\s+assets?\s+(?:of\s+(?:discontinued\s+operations|disposal\s+group)\s+)?(?:classified\s+as\s+)?held\s+for\s+sale\b|\bdisposal\s+group\s+net\s+assets?\b/i.test(l)) {
    return "HFS_NET_ASSETS";
  }
  // RT42-08 & RT42-09: Support "Total assets of discontinued operations/disposal group held for sale",
  // while rejecting component breakdown rows like "Assets held for sale - Cash" or "Liabilities held for sale - Accounts payable"!
  const isHfsComponent =
    /\bheld\s+for\s+sale\s*[-–—:]\s*\S+/i.test(l) ||
    (/\b(?:cash|receivables?|inventory|inventories|pp&e|property|goodwill|intangibles?|payables?|accrued|debt|leases?|deferred)\b/i.test(l) &&
      !/\btotal\b/i.test(l));
  if (!isHfsComponent && /\b(?:total\s+)?assets?\s+(?:of\s+(?:discontinued\s+operations|disposal\s+group)\s+)?(?:classified\s+as\s+)?held\s+for\s+sale\b/i.test(l)) {
    return "HFS_ASSETS";
  }
  if (
    !isHfsComponent &&
    /\b(?:total\s+)?liabilities?\s+(?:(?:of\s+(?:discontinued\s+operations|disposal\s+group)|associated\s+with\s+assets?|directly\s+associated\s+with\s+assets?)\s+)?(?:classified\s+as\s+)?held\s+for\s+sale\b/i.test(
      l,
    )
  ) {
    return "HFS_LIABILITIES";
  }

  return null;
}

export function runDiscontinuedOpsAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: DiscOpsAuditOptions = {},
): DiscOpsAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): DiscOpsAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 205-20 / IFRS 5",
      periodCount: 0,
      hasIncomeBridge: false,
      hasHfsValuation: false,
      hasDisposalGain: false,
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
    // RT42-22: Emit explicit guidance when only a PDF is loaded!
    return emptyReport(
      "USD",
      input.pdfModel
        ? ["ASC 205-20 / IFRS 5 Discontinued Operations & Held-for-Sale audit requires an Excel, CSV, or TSV workbook."]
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

  const checks: DiscOpsAuditCheck[] = [];
  const schedule: DiscOpsPeriodSnapshot[] = [];
  const warnings: string[] = [];

  const pushCheck = (c: Omit<DiscOpsAuditCheck, "id">) => {
    checks.push({ id: `DO-${checks.length + 1}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 205-20 / IFRS 5";
  let anySheetMatched = false;
  let hasIncomeBridge = false;
  let hasHfsValuation = false;
  let hasDisposalGain = false;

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
      // RT42-15: Scan up to row 8 so title/unit banners below row 4 are captured!
      if (cell.row <= 8) {
        const st = getStringFromCell(cell);
        if (st) bannerText += st + " ";
      }
    }

    const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const mentionsIfrs5 = /\bifrs\s*5\b|\bifrs\b/i.test(bannerText);
    const mentionsAsc205 = /\basc\s*205(?:-20)?\b|\basc\s*360-10-45\b/i.test(bannerText);
    const sheetStd =
      mentionsIfrs5 && !mentionsAsc205
        ? "IFRS 5"
        : mentionsAsc205 && !mentionsIfrs5
          ? "ASC 205-20"
          : "ASC 205-20 / IFRS 5";
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : Math.max(1, sheetScale * 0.01);
    // RT42-12: Exact 1-cent SEC 10-K EPS rounding tolerance (`0.01 + 1e-9`) — avoids IEEE-754 acceptance of $0.02 breaks!
    const epsTol = 0.01 + 1e-9;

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

    // RT42-17: Disambiguate duplicate period column headers (e.g. two "FY 2025" disposal groups) & warn!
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

    interface ExtractedCell {
      value: number;
      label: string;
      ref: DiscOpsCellRef;
      isTotal?: boolean;
    }
    const seriesByCol = new Map<number, Map<DiscOpsKey, ExtractedCell>>();
    const errByCol = new Map<number, Map<DiscOpsKey, { err: string; label: string; ref: DiscOpsCellRef }>>();
    const matched = new Set<DiscOpsKey>();

    for (let r = Math.max(1, headerRow + 1); r <= Math.min(maxRow, 300); r++) {
      const lc = grid.get(`${r}:${labelCol}`);
      const label = lc ? getStringFromCell(lc) : "";
      if (!label) continue;
      const key = classifyDiscOpsLabel(label);
      if (!key) continue;

      const rowSc = detectUnitScaleFromText(label);
      const effSc = PER_SHARE_DISC_KEYS.has(key) ? 1 : rowSc !== 1 ? rowSc : sheetScale;
      const isTotalRow = /\btotal\b/i.test(label);

      for (const p of periods) {
        const cell = grid.get(`${r}:${p.col}`);
        if (!cell || isPercentFormatCode(cell.numFmt)) continue;
        const err = getCellErrorString(cell);
        if (err) {
          let ce = errByCol.get(p.col);
          if (!ce) {
            ce = new Map();
            errByCol.set(p.col, ce);
          }
          // RT42-10: Preserve first error on a key instead of silently overwriting!
          if (!ce.has(key)) {
            ce.set(key, { err, label, ref: { sheet: sheet.name, address: cell.address, label } });
          }
          matched.add(key);
          continue;
        }
        const n = getNumericFromCell(cell);
        if (n === null) continue;
        let cm = seriesByCol.get(p.col);
        if (!cm) {
          cm = new Map();
          seriesByCol.set(p.col, cm);
        }
        // RT42-09: For HFS_ASSETS / HFS_LIABILITIES, let an explicit "Total ..." row supersede an earlier non-total row!
        const existing = cm.get(key);
        if (!existing || ((key === "HFS_ASSETS" || key === "HFS_LIABILITIES") && isTotalRow && !existing.isTotal)) {
          cm.set(key, {
            value: n * effSc,
            label,
            ref: { sheet: sheet.name, address: cell.address, label },
            isTotal: isTotalRow,
          });
          matched.add(key);
        }
      }
    }

    // Strict ASC 205-20 / IFRS 5 anchor guard so generic P&L / BS sheets NEVER false-activate!
    const hasDiscAnchor =
      matched.has("DISC_NET") ||
      matched.has("DISC_PRETAX") ||
      matched.has("DISPOSAL_GAIN_PRETAX") ||
      matched.has("BASIC_EPS_DISC") ||
      matched.has("DILUTED_EPS_DISC") ||
      matched.has("HFS_ASSETS") ||
      matched.has("HFS_LIABILITIES") ||
      matched.has("HFS_NET_ASSETS") ||
      matched.has("HFS_FVLCTS") ||
      matched.has("HFS_IMPAIRMENT") ||
      matched.has("HFS_RECOVERY");

    const hasVerifiablePair =
      (matched.has("CONT_INCOME") && matched.has("DISC_NET") && matched.has("CONSOL_NI")) ||
      (matched.has("DISC_PRETAX") && matched.has("DISC_NET")) ||
      (matched.has("BASIC_EPS_CONT") && matched.has("BASIC_EPS_DISC") && matched.has("BASIC_EPS_TOTAL")) ||
      (matched.has("DILUTED_EPS_CONT") && matched.has("DILUTED_EPS_DISC") && matched.has("DILUTED_EPS_TOTAL")) ||
      (matched.has("HFS_ASSETS") && matched.has("HFS_LIABILITIES") && matched.has("HFS_NET_ASSETS")) ||
      (matched.has("HFS_FAIR_VALUE") && matched.has("HFS_COSTS_TO_SELL") && matched.has("HFS_FVLCTS")) ||
      (matched.has("HFS_PRE_WD_CV") &&
        (matched.has("HFS_FVLCTS") || matched.has("HFS_IMPAIRMENT") || matched.has("HFS_RECOVERY")) &&
        (matched.has("HFS_REPORTED_CV") || matched.has("HFS_NET_ASSETS") || matched.has("HFS_ASSETS"))) ||
      (matched.has("SALE_PROCEEDS") && matched.has("DISPOSED_NET_ASSETS") && matched.has("DISPOSAL_GAIN_PRETAX")) ||
      (hasDiscAnchor && errByCol.size > 0);

    if (!hasDiscAnchor || !hasVerifiablePair) continue;

    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = sheetCurrency;
    seenCurrencies.add(sheetCurrency);
    if (primaryStandard === "ASC 205-20 / IFRS 5" && sheetStd !== "ASC 205-20 / IFRS 5") {
      primaryStandard = sheetStd;
    }

    // Sort periods chronologically (fixes reverse-chronological 10-K columns!)
    const orderedPeriods = [...periods].sort((a, b) => {
      const pa = parsePureTemporalPeriod(a.label);
      const pb = parsePureTemporalPeriod(b.label);
      if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
      return a.col - b.col;
    });

    // RT42-01: Determine sheet-level tax sign convention for mixed "expense (benefit)" labels WITHOUT peeking at discNet!
    let sheetMixedTaxConvention: "SIGNED_PNL" | "EXPENSE_POSITIVE" = "EXPENSE_POSITIVE";
    for (const pInfo of orderedPeriods) {
      const pm = seriesByCol.get(pInfo.col);
      if (!pm) continue;
      const pPre = pm.get("DISC_PRETAX");
      const pDisp = pm.get("DISPOSAL_GAIN_PRETAX");
      const pTax = pm.get("DISC_TAX");
      if (!pPre || !pTax || Math.abs(pTax.value) <= 1e-9) continue;
      const totPre = pPre.value + (pDisp?.value ?? 0);
      if (Math.abs(totPre) <= 1e-9) continue;
      // Economic polarity: on pre-tax profit, negative tax is signed P&L (-tax = expense), positive tax is expense-positive!
      sheetMixedTaxConvention = totPre * pTax.value < 0 ? "SIGNED_PNL" : "EXPENSE_POSITIVE";
      break;
    }

    for (const pInfo of orderedPeriods) {
      const m = seriesByCol.get(pInfo.col) ?? new Map<DiscOpsKey, ExtractedCell>();
      const errs = errByCol.get(pInfo.col) ?? new Map<DiscOpsKey, { err: string; label: string; ref: DiscOpsCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      const period = pInfo.label;
      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "DISC_OPS_EVAL_ERROR",
          accountKey: "DISC_ERR",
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
      const hasErr = (...keys: DiscOpsKey[]) => keys.some((k) => errs.has(k));

      const snapRefs = Array.from(m.values()).map((v) => v.ref);
      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period,
        periodIndex: schedule.length,
        continuingIncome: m.get("CONT_INCOME")?.value,
        discOpsPreTax: m.get("DISC_PRETAX")?.value,
        disposalGainPreTax: m.get("DISPOSAL_GAIN_PRETAX")?.value,
        discOpsTax: m.get("DISC_TAX")?.value,
        discOpsNet: m.get("DISC_NET")?.value,
        consolidatedNetIncome: m.get("CONSOL_NI")?.value,
        basicEpsCont: m.get("BASIC_EPS_CONT")?.value,
        basicEpsDisc: m.get("BASIC_EPS_DISC")?.value,
        basicEpsTotal: m.get("BASIC_EPS_TOTAL")?.value,
        dilutedEpsCont: m.get("DILUTED_EPS_CONT")?.value,
        dilutedEpsDisc: m.get("DILUTED_EPS_DISC")?.value,
        dilutedEpsTotal: m.get("DILUTED_EPS_TOTAL")?.value,
        hfsAssetsTotal: m.get("HFS_ASSETS")?.value,
        hfsLiabilitiesTotal: m.get("HFS_LIABILITIES")?.value,
        hfsNetAssets: m.get("HFS_NET_ASSETS")?.value,
        hfsPreWriteDownCv: m.get("HFS_PRE_WD_CV")?.value,
        hfsImpairment: m.get("HFS_IMPAIRMENT")?.value,
        hfsRecovery: m.get("HFS_RECOVERY")?.value,
        hfsFairValue: m.get("HFS_FAIR_VALUE")?.value,
        hfsCostsToSell: m.get("HFS_COSTS_TO_SELL")?.value,
        hfsFvlcts: m.get("HFS_FVLCTS")?.value,
        hfsReportedCv: m.get("HFS_REPORTED_CV")?.value,
        saleProceeds: m.get("SALE_PROCEEDS")?.value,
        disposalSellingCosts: m.get("DISPOSAL_COSTS")?.value,
        disposedNetAssetsCv: m.get("DISPOSED_NET_ASSETS")?.value,
        ctaReclassified: m.get("CTA_RECLASSIFIED")?.value,
        refs: snapRefs,
      });

      // ── CHECK 1A: Continuing + Discontinued Operations = Consolidated Net Income ──
      const cont = m.get("CONT_INCOME");
      const discNet = m.get("DISC_NET");
      const consolNi = m.get("CONSOL_NI");
      if (!hasErr("CONT_INCOME", "DISC_NET", "CONSOL_NI") && cont && discNet && consolNi) {
        hasIncomeBridge = true;
        const expNi = cont.value + discNet.value;
        const diff = Math.abs(consolNi.value - expNi);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "DISC_OPS_INCOME_BRIDGE",
          accountKey: "INCOME_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok
            ? `ASC 205-20 Continuing + Discontinued = Consolidated Net Income (${period})`
            : `ASC 205-20 Continuing + Discontinued Net Income Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNi,
          actualValue: consolNi.value,
          formattedExpected: fmtCurrency(expNi, sheetCurrency),
          formattedActual: fmtCurrency(consolNi.value, sheetCurrency),
          detail: ok
            ? `Continuing Ops (${fmtCurrency(cont.value, sheetCurrency)}) + Discontinued Ops (${fmtCurrency(discNet.value, sheetCurrency)}) ties to Consolidated Net Income (${fmtCurrency(consolNi.value, sheetCurrency)}).`
            : `Expected Consolidated Net Income ${fmtCurrency(expNi, sheetCurrency)}, but schedule reports ${fmtCurrency(consolNi.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [cont.ref, discNet.ref, consolNi.ref],
        });

        // CHECK 4 (RT42-16): Material Discontinued Operations Earnings-Mix Watch (>25% of |Consolidated NI| OR 100% offset when Consol NI ≈ 0!)
        if (Math.abs(consolNi.value) <= moneyTol && Math.abs(discNet.value) > moneyTol) {
          pushCheck({
            kind: "DISC_OPS_QUALITY_WATCH",
            accountKey: "QUALITY_WATCH",
            sheet: sheet.name,
            period,
            title: `Material Discontinued Operations Complete Earnings Offset Watch (${period})`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: 0.25,
            actualValue: 1,
            formattedExpected: "<= 25.0%",
            formattedActual: "100%+ offset",
            detail: `Discontinued Operations (${fmtCurrency(discNet.value, sheetCurrency)}) fully offsets Continuing Operations (${fmtCurrency(cont.value, sheetCurrency)}), leaving Consolidated Net Income near zero (${fmtCurrency(consolNi.value, sheetCurrency)}) — verify continuing-ops run-rate.`,
            refs: [cont.ref, discNet.ref, consolNi.ref],
          });
        } else if (Math.abs(consolNi.value) > moneyTol) {
          const share = Math.abs(discNet.value) / Math.abs(consolNi.value);
          if (share > 0.25) {
            const oppSignNote =
              cont.value * discNet.value < 0 && Math.abs(discNet.value) > Math.abs(consolNi.value)
                ? ` (opposing sign to Continuing Ops ${fmtCurrency(cont.value, sheetCurrency)} magnifies share above 100%)`
                : "";
            pushCheck({
              kind: "DISC_OPS_QUALITY_WATCH",
              accountKey: "QUALITY_WATCH",
              sheet: sheet.name,
              period,
              title: `Material Discontinued Operations Earnings-Mix Watch (${(share * 100).toFixed(1)}%) (${period})`,
              status: "WARNING",
              severity: "AMBER",
              expectedValue: 0.25,
              actualValue: share,
              formattedExpected: "<= 25.0%",
              formattedActual: `${(share * 100).toFixed(1)}%`,
              detail: `Discontinued Operations (${fmtCurrency(discNet.value, sheetCurrency)}) represents ${(share * 100).toFixed(1)}% of Consolidated Net Income (${fmtCurrency(consolNi.value, sheetCurrency)})${oppSignNote} — verify carve-out standalone EBITDA & continuing-ops run-rate.`,
              refs: [discNet.ref, consolNi.ref],
            });
          }
        }
      }

      // ── CHECK 1B (RT42-01): Pre-Tax Discontinued Ops + Pre-Tax Disposal Gain ± Tax === Discontinued Ops, Net of Tax ──
      // NEVER peek at `discNet` to flip tax sign! Enforce strict label polarity & sheet-level economic convention.
      const discPre = m.get("DISC_PRETAX");
      const dispGain = m.get("DISPOSAL_GAIN_PRETAX");
      const discTax = m.get("DISC_TAX");
      if (!hasErr("DISC_PRETAX", "DISPOSAL_GAIN_PRETAX", "DISC_TAX", "DISC_NET") && discPre && discNet && (dispGain || discTax)) {
        hasIncomeBridge = true;
        const preTaxTot = discPre.value + (dispGain?.value ?? 0);
        let expNet = preTaxTot;
        if (discTax) {
          const tl = discTax.label.toLowerCase();
          const hasExpWord = /\b(?:expense|provision)\b/i.test(tl);
          const hasBenWord = /\bbenefit\b/i.test(tl);
          if (hasExpWord && !hasBenWord) {
            // Explicit tax expense/provision only -> ALWAYS reduces after-tax income regardless of +12 vs -12 display!
            expNet = preTaxTot - Math.abs(discTax.value);
          } else if (hasBenWord && !hasExpWord) {
            // Explicit tax benefit only -> ALWAYS increases after-tax income / reduces after-tax loss!
            expNet = preTaxTot + Math.abs(discTax.value);
          } else {
            // Mixed "expense (benefit)" or generic "income tax" -> apply consistent sheet-level economic convention!
            expNet = sheetMixedTaxConvention === "SIGNED_PNL" ? preTaxTot + discTax.value : preTaxTot - discTax.value;
          }
        }
        const diff = Math.abs(discNet.value - expNet);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "DISC_OPS_INCOME_BRIDGE",
          accountKey: "DISC_TAX_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok
            ? `Discontinued Operations Pre-Tax to Net-of-Tax Bridge (${period})`
            : `Discontinued Operations Pre-Tax to Net-of-Tax Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNet,
          actualValue: discNet.value,
          formattedExpected: fmtCurrency(expNet, sheetCurrency),
          formattedActual: fmtCurrency(discNet.value, sheetCurrency),
          detail: ok
            ? `Pre-Tax Discontinued Ops (${fmtCurrency(preTaxTot, sheetCurrency)}) net of tax ties to Discontinued Operations, Net of Tax (${fmtCurrency(discNet.value, sheetCurrency)}).`
            : `Expected Discontinued Operations Net of Tax ${fmtCurrency(expNet, sheetCurrency)}, but schedule reports ${fmtCurrency(discNet.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [discPre.ref, dispGain?.ref, discTax?.ref, discNet.ref].filter((x): x is DiscOpsCellRef => Boolean(x)),
        });
      }

      // ── CHECK 1C: Basic & Diluted EPS Additivity Proofs ──
      const bCont = m.get("BASIC_EPS_CONT");
      const bDisc = m.get("BASIC_EPS_DISC");
      const bTot = m.get("BASIC_EPS_TOTAL");
      if (!hasErr("BASIC_EPS_CONT", "BASIC_EPS_DISC", "BASIC_EPS_TOTAL") && bCont && bDisc && bTot) {
        hasIncomeBridge = true;
        const exp = bCont.value + bDisc.value;
        const diff = Math.abs(bTot.value - exp);
        const ok = diff <= epsTol;
        pushCheck({
          kind: "DISC_OPS_INCOME_BRIDGE",
          accountKey: "BASIC_EPS",
          sheet: sheet.name,
          period,
          title: ok ? `Basic EPS Continuing + Discontinued Proof (${period})` : `Basic EPS Additivity Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: exp,
          actualValue: bTot.value,
          formattedExpected: fmtEps(exp, sheetCurrency),
          formattedActual: fmtEps(bTot.value, sheetCurrency),
          detail: ok
            ? `Basic EPS Continuing (${fmtEps(bCont.value, sheetCurrency)}) + Discontinued (${fmtEps(bDisc.value, sheetCurrency)}) ties to Total Basic EPS (${fmtEps(bTot.value, sheetCurrency)}).`
            : `Expected Total Basic EPS ${fmtEps(exp, sheetCurrency)}, but schedule reports ${fmtEps(bTot.value, sheetCurrency)}.`,
          refs: [bCont.ref, bDisc.ref, bTot.ref],
        });
      }
      const dCont = m.get("DILUTED_EPS_CONT");
      const dDisc = m.get("DILUTED_EPS_DISC");
      const dTot = m.get("DILUTED_EPS_TOTAL");
      if (!hasErr("DILUTED_EPS_CONT", "DILUTED_EPS_DISC", "DILUTED_EPS_TOTAL") && dCont && dDisc && dTot) {
        hasIncomeBridge = true;
        const exp = dCont.value + dDisc.value;
        const diff = Math.abs(dTot.value - exp);
        const ok = diff <= epsTol;
        pushCheck({
          kind: "DISC_OPS_INCOME_BRIDGE",
          accountKey: "DILUTED_EPS",
          sheet: sheet.name,
          period,
          title: ok ? `Diluted EPS Continuing + Discontinued Proof (${period})` : `Diluted EPS Additivity Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: exp,
          actualValue: dTot.value,
          formattedExpected: fmtEps(exp, sheetCurrency),
          formattedActual: fmtEps(dTot.value, sheetCurrency),
          detail: ok
            ? `Diluted EPS Continuing (${fmtEps(dCont.value, sheetCurrency)}) + Discontinued (${fmtEps(dDisc.value, sheetCurrency)}) ties to Total Diluted EPS (${fmtEps(dTot.value, sheetCurrency)}).`
            : `Expected Total Diluted EPS ${fmtEps(exp, sheetCurrency)}, but schedule reports ${fmtEps(dTot.value, sheetCurrency)}.`,
          refs: [dCont.ref, dDisc.ref, dTot.ref],
        });
      }

      // ── CHECK 2A: HFS Net Assets Disposal Group Proof (`Assets HFS - Liabilities HFS === Net Assets HFS`) ──
      const hfsA = m.get("HFS_ASSETS");
      const hfsL = m.get("HFS_LIABILITIES");
      const hfsNet = m.get("HFS_NET_ASSETS");
      if (!hasErr("HFS_ASSETS", "HFS_LIABILITIES", "HFS_NET_ASSETS") && hfsA && hfsL && hfsNet) {
        hasHfsValuation = true;
        const expNet = hfsA.value - Math.abs(hfsL.value);
        const diff = Math.abs(hfsNet.value - expNet);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "DISC_OPS_HFS_PROOF",
          accountKey: "HFS_NET_ASSETS",
          sheet: sheet.name,
          period,
          title: ok ? `HFS Disposal Group Net Assets Proof (${period})` : `HFS Disposal Group Net Assets Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNet,
          actualValue: hfsNet.value,
          formattedExpected: fmtCurrency(expNet, sheetCurrency),
          formattedActual: fmtCurrency(hfsNet.value, sheetCurrency),
          detail: ok
            ? `Assets Held for Sale (${fmtCurrency(hfsA.value, sheetCurrency)}) − Liabilities Held for Sale (${fmtCurrency(Math.abs(hfsL.value), sheetCurrency)}) ties to Net Assets Held for Sale (${fmtCurrency(hfsNet.value, sheetCurrency)}).`
            : `Expected Net Assets Held for Sale ${fmtCurrency(expNet, sheetCurrency)}, but schedule reports ${fmtCurrency(hfsNet.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [hfsA.ref, hfsL.ref, hfsNet.ref],
        });
      }

      // ── CHECK 2B: Fair Value Less Costs to Sell (`FVLCTS = Fair Value - Costs to Sell`) ──
      const hfsFv = m.get("HFS_FAIR_VALUE");
      const hfsCts = m.get("HFS_COSTS_TO_SELL");
      const hfsFvlcts = m.get("HFS_FVLCTS");
      if (!hasErr("HFS_FAIR_VALUE", "HFS_COSTS_TO_SELL", "HFS_FVLCTS") && hfsFv && hfsCts && hfsFvlcts) {
        hasHfsValuation = true;
        const expFvlcts = hfsFv.value - Math.abs(hfsCts.value);
        const diff = Math.abs(hfsFvlcts.value - expFvlcts);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "DISC_OPS_HFS_PROOF",
          accountKey: "HFS_FVLCTS",
          sheet: sheet.name,
          period,
          title: ok ? `Fair Value Less Costs to Sell (FVLCTS) Proof (${period})` : `Fair Value Less Costs to Sell (FVLCTS) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expFvlcts,
          actualValue: hfsFvlcts.value,
          formattedExpected: fmtCurrency(expFvlcts, sheetCurrency),
          formattedActual: fmtCurrency(hfsFvlcts.value, sheetCurrency),
          detail: ok
            ? `Fair Value (${fmtCurrency(hfsFv.value, sheetCurrency)}) − Costs to Sell (${fmtCurrency(Math.abs(hfsCts.value), sheetCurrency)}) ties to FVLCTS (${fmtCurrency(hfsFvlcts.value, sheetCurrency)}).`
            : `Expected FVLCTS ${fmtCurrency(expFvlcts, sheetCurrency)}, but schedule reports ${fmtCurrency(hfsFvlcts.value, sheetCurrency)}.`,
          refs: [hfsFv.ref, hfsCts.ref, hfsFvlcts.ref],
        });
      }

      // ── CHECK 2C (RT42-02, RT42-04, RT42-11): ASC 360-10-35-43 / IFRS 5.15 Lower of Carrying Value or FVLCTS & Recovery Proof ──
      const preWd = m.get("HFS_PRE_WD_CV");
      const hfsImp = m.get("HFS_IMPAIRMENT");
      const hfsRec = m.get("HFS_RECOVERY");
      // RT42-02: NEVER substitute gross HFS_ASSETS when HFS_LIABILITIES is present — derive net (Assets - |Liabilities|)!
      const repCvDirect = m.get("HFS_REPORTED_CV");
      let repCvVal: number | undefined;
      let repCvRefs: DiscOpsCellRef[] = [];
      let repCvErrKeys: DiscOpsKey[] = [];
      if (repCvDirect) {
        repCvVal = repCvDirect.value;
        repCvRefs = [repCvDirect.ref];
        repCvErrKeys = ["HFS_REPORTED_CV"];
      } else if (hfsNet) {
        repCvVal = hfsNet.value;
        repCvRefs = [hfsNet.ref];
        repCvErrKeys = ["HFS_NET_ASSETS"];
      } else if (hfsA && hfsL) {
        repCvVal = hfsA.value - Math.abs(hfsL.value);
        repCvRefs = [hfsA.ref, hfsL.ref];
        repCvErrKeys = ["HFS_ASSETS", "HFS_LIABILITIES"];
      } else if (hfsA && !errs.has("HFS_LIABILITIES")) {
        repCvVal = hfsA.value;
        repCvRefs = [hfsA.ref];
        repCvErrKeys = ["HFS_ASSETS"];
      }

      // RT42-11: Track exact keys actually consumed for FVLCTS so unrelated cell errors never hide HFS breaks!
      let effFvlcts: number | undefined;
      let fvlctsRefs: DiscOpsCellRef[] = [];
      let fvlctsErrKeys: DiscOpsKey[] = [];
      if (hfsFvlcts) {
        effFvlcts = hfsFvlcts.value;
        fvlctsRefs = [hfsFvlcts.ref];
        fvlctsErrKeys = ["HFS_FVLCTS"];
      } else if (hfsFv && hfsCts) {
        effFvlcts = hfsFv.value - Math.abs(hfsCts.value);
        fvlctsRefs = [hfsFv.ref, hfsCts.ref];
        fvlctsErrKeys = ["HFS_FAIR_VALUE", "HFS_COSTS_TO_SELL"];
      }

      // RT42-04: Detect valid subsequent recovery/reversal of prior HFS write-down (ASC 360-10-35-40 / IFRS 5.21)!
      const isSignedRecoveryOnImp =
        hfsImp !== undefined &&
        hfsImp.value < 0 &&
        preWd !== undefined &&
        ((effFvlcts !== undefined && effFvlcts > preWd.value + moneyTol) || /\b(?:recovery|reversal)\b/i.test(hfsImp.label));
      const recoveryAmt =
        hfsRec !== undefined
          ? Math.abs(hfsRec.value)
          : isSignedRecoveryOnImp
            ? Math.abs(hfsImp!.value)
            : 0;

      if (
        preWd &&
        effFvlcts !== undefined &&
        repCvVal !== undefined &&
        !hasErr("HFS_PRE_WD_CV", ...fvlctsErrKeys, ...repCvErrKeys)
      ) {
        hasHfsValuation = true;
        // Ceiling under ASC 360-10-35-40: never above FVLCTS, and never above preWd + documented reversal/recovery!
        const ceilingCv = preWd.value + recoveryAmt;
        const expLower = Math.min(ceilingCv, effFvlcts);
        const diff = Math.abs(repCvVal - expLower);
        const ok = diff <= moneyTol;
        const isWriteUp = repCvVal > ceilingCv + moneyTol;
        const isMissingWriteDown = effFvlcts < ceilingCv - moneyTol && repCvVal > effFvlcts + moneyTol;
        pushCheck({
          kind: "DISC_OPS_HFS_PROOF",
          accountKey: "HFS_LOWER_OF_CV_FVLCTS",
          sheet: sheet.name,
          period,
          title: ok
            ? `ASC 360-10-45 Lower of Carrying Value or FVLCTS Proof (${period})`
            : isWriteUp
              ? `ASC 360-10-45 Illegal HFS Write-Up Above Carrying Value (${period})`
              : isMissingWriteDown
                ? `ASC 360-10-45 Missing HFS Write-Down to FVLCTS (${period})`
                : `ASC 360-10-45 HFS Valuation Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expLower,
          actualValue: repCvVal,
          formattedExpected: fmtCurrency(expLower, sheetCurrency),
          formattedActual: fmtCurrency(repCvVal, sheetCurrency),
          detail: ok
            ? `Reported HFS Carrying Value (${fmtCurrency(repCvVal, sheetCurrency)}) equals min(${recoveryAmt > 0 ? `Recovered CV ${fmtCurrency(ceilingCv, sheetCurrency)}` : `Pre-Write-Down CV ${fmtCurrency(preWd.value, sheetCurrency)}`}, FVLCTS ${fmtCurrency(effFvlcts, sheetCurrency)}).`
            : `Expected HFS Carrying Value ${fmtCurrency(expLower, sheetCurrency)} (lower of ${recoveryAmt > 0 ? `Recovered CV ${fmtCurrency(ceilingCv, sheetCurrency)}` : `Pre-Write-Down CV ${fmtCurrency(preWd.value, sheetCurrency)}`} and FVLCTS ${fmtCurrency(effFvlcts, sheetCurrency)}), but schedule reports ${fmtCurrency(repCvVal, sheetCurrency)}.`,
          refs: [preWd.ref, ...fvlctsRefs, hfsRec?.ref, isSignedRecoveryOnImp ? hfsImp?.ref : undefined, ...repCvRefs].filter(
            (x): x is DiscOpsCellRef => Boolean(x),
          ),
        });
      }
      if (
        preWd &&
        (hfsImp || hfsRec) &&
        repCvVal !== undefined &&
        !hasErr("HFS_PRE_WD_CV", ...(hfsImp ? (["HFS_IMPAIRMENT"] as DiscOpsKey[]) : []), ...(hfsRec ? (["HFS_RECOVERY"] as DiscOpsKey[]) : []), ...repCvErrKeys)
      ) {
        hasHfsValuation = true;
        const impDelta = hfsImp ? (isSignedRecoveryOnImp ? Math.abs(hfsImp.value) : -Math.abs(hfsImp.value)) : 0;
        const recDelta = hfsRec ? Math.abs(hfsRec.value) : 0;
        const expAfterImp = preWd.value + impDelta + recDelta;
        const diff = Math.abs(repCvVal - expAfterImp);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "DISC_OPS_HFS_PROOF",
          accountKey: "HFS_IMPAIRMENT_BRIDGE",
          sheet: sheet.name,
          period,
          title: ok ? `HFS Valuation Allowance Bridge (${period})` : `HFS Valuation Allowance Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAfterImp,
          actualValue: repCvVal,
          formattedExpected: fmtCurrency(expAfterImp, sheetCurrency),
          formattedActual: fmtCurrency(repCvVal, sheetCurrency),
          detail: ok
            ? `Pre-Write-Down CV (${fmtCurrency(preWd.value, sheetCurrency)}) ${impDelta + recDelta >= 0 ? `+ HFS Recovery (${fmtCurrency(impDelta + recDelta, sheetCurrency)})` : `− HFS Impairment (${fmtCurrency(Math.abs(impDelta + recDelta), sheetCurrency)})`} ties to HFS Carrying Value (${fmtCurrency(repCvVal, sheetCurrency)}).`
            : `Expected HFS Carrying Value after valuation allowance adjustment ${fmtCurrency(expAfterImp, sheetCurrency)}, but schedule reports ${fmtCurrency(repCvVal, sheetCurrency)}.`,
          refs: [preWd.ref, hfsImp?.ref, hfsRec?.ref, ...repCvRefs].filter((x): x is DiscOpsCellRef => Boolean(x)),
        });
      }

      // ── CHECK 3 (RT42-03): Divestiture / Disposal Gain or Loss Proof (Preserves Net-Liability Negative Carrying Value!) ──
      const proceeds = m.get("SALE_PROCEEDS");
      const sellCosts = m.get("DISPOSAL_COSTS");
      const dispNetAssets = m.get("DISPOSED_NET_ASSETS");
      const cta = m.get("CTA_RECLASSIFIED");
      if (
        !hasErr("SALE_PROCEEDS", "DISPOSAL_COSTS", "DISPOSED_NET_ASSETS", "CTA_RECLASSIFIED", "DISPOSAL_GAIN_PRETAX") &&
        proceeds &&
        dispNetAssets &&
        dispGain
      ) {
        hasDisposalGain = true;
        // RT42-03: Disposing of net liabilities (dispNetAssets < 0) INCREASES the pre-tax gain (`proceeds - (-20) = proceeds + 20`)!
        // Only treat negative dispNetAssets as an already-signed deduction if the label explicitly starts with "Less:" / "Deduct:"!
        const isExplicitLessRow = /^(?:less|deduct|minus)\b/i.test(dispNetAssets.label.trim());
        const netAssetsEffect =
          isExplicitLessRow && dispNetAssets.value < 0 ? dispNetAssets.value : -dispNetAssets.value;
        const expGain =
          proceeds.value -
          Math.abs(sellCosts?.value ?? 0) +
          netAssetsEffect +
          (cta?.value ?? 0);
        const diff = Math.abs(dispGain.value - expGain);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "DISC_OPS_DISPOSAL_GAIN_PROOF",
          accountKey: "DISPOSAL_GAIN",
          sheet: sheet.name,
          period,
          title: ok ? `ASC 205-20 Pre-Tax Gain/(Loss) on Disposal Proof (${period})` : `ASC 205-20 Pre-Tax Gain/(Loss) on Disposal Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expGain,
          actualValue: dispGain.value,
          formattedExpected: fmtCurrency(expGain, sheetCurrency),
          formattedActual: fmtCurrency(dispGain.value, sheetCurrency),
          detail: ok
            ? `Sale Proceeds (${fmtCurrency(proceeds.value, sheetCurrency)}) − Selling Costs − Net Assets/(Liabilities) Disposed (${fmtCurrency(dispNetAssets.value, sheetCurrency)})${cta ? ` + CTA (${fmtCurrency(cta.value, sheetCurrency)})` : ""} ties to Pre-Tax Gain/(Loss) on Disposal (${fmtCurrency(dispGain.value, sheetCurrency)}).`
            : `Expected Pre-Tax Gain/(Loss) on Disposal ${fmtCurrency(expGain, sheetCurrency)}, but schedule reports ${fmtCurrency(dispGain.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [proceeds.ref, sellCosts?.ref, dispNetAssets.ref, cta?.ref, dispGain.ref].filter((x): x is DiscOpsCellRef => Boolean(x)),
        });
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across ASC 205-20 / IFRS 5 discontinued operations schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: DiscOpsAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const sortedSched = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    return a.periodIndex - b.periodIndex;
  });
  const rev = [...sortedSched].reverse();
  const latestDisc = rev.find((s) => s.discOpsNet !== undefined);
  const latestHfs = rev.find((s) => s.hfsNetAssets !== undefined || s.hfsReportedCv !== undefined);
  const latestGain = rev.find((s) => s.disposalGainPreTax !== undefined);

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      periodCount: schedule.length,
      hasIncomeBridge,
      hasHfsValuation,
      hasDisposalGain,
      latestDiscOpsNet: latestDisc?.discOpsNet,
      latestDiscOpsNetCurrency: latestDisc?.currency ?? primaryCurrency ?? wbCurrency,
      latestHfsNetAssets: latestHfs?.hfsNetAssets ?? latestHfs?.hfsReportedCv,
      latestHfsNetAssetsCurrency: latestHfs?.currency ?? primaryCurrency ?? wbCurrency,
      latestDisposalGainPreTax: latestGain?.disposalGainPreTax,
      latestDisposalGainCurrency: latestGain?.currency ?? primaryCurrency ?? wbCurrency,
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

export function buildDiscontinuedOpsAuditMemoMarkdown(
  report: DiscOpsAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot ASC 205-20 / IFRS 5 Discontinued Operations & Held-for-Sale Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${mdCell(report.metrics.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (report.metrics.latestDiscOpsNet !== undefined) {
    lines.push(
      `- **Discontinued Operations, Net of Tax:** ${fmtCurrency(report.metrics.latestDiscOpsNet, report.metrics.latestDiscOpsNetCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestHfsNetAssets !== undefined) {
    lines.push(
      `- **Net Assets Held for Sale (HFS):** ${fmtCurrency(report.metrics.latestHfsNetAssets, report.metrics.latestHfsNetAssetsCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestDisposalGainPreTax !== undefined) {
    lines.push(
      `- **Pre-Tax Gain/(Loss) on Disposal:** ${fmtCurrency(report.metrics.latestDisposalGainPreTax, report.metrics.latestDisposalGainCurrency ?? ccy)}`,
    );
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 205-20 / IFRS 5 discontinued operations & HFS verifier)._`,
  );
  return lines.join("\n");
}
