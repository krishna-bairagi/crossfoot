/**
 * Crossfoot v5.1.0 — Institutional ASC 835-30 (ASU 2015-03) / IFRS 9 Debt Issuance Costs,
 * Bond Discount / Premium & Effective Interest Rate (EIR) Amortization Schedule Audit Engine!
 *
 * Hardened against Round 41 Staff Red-Team Audit (`RT41-01` .. `RT41-17`):
 *  - Path A (Row-per-Period EIR Amortization Table):
 *    1. Compound amortization headers (`Discount / Premium Amortization`, `Discount & DIC Amortization`) routed cleanly to `TOTAL_AMORT`!
 *    2. Full Amortizing Term Loan / Scheduled Principal Repayment support (tracks running `begPrincipal` for Cash Coupon & `endPrincipal` for Carrying Value / Maturity Par = 0)!
 *    3. Combined Premium + DIC Amortization (`expNetDelta = effInt - cashCoupon` vs `|disc| + |dic| - |prem|`) + Premium positive-or-negative `TOTAL_AMORT` + Unamortized Premium rollforward!
 *    4. Contra-liability sign-convention lock (positive magnitude vs negative contra-liability), detecting mid-schedule sign reversals & zero-crossing over-amortization in BOTH directions!
 *    5. Auto-inferred payment frequency (`H1/H2` -> 2, `Q1-Q4` -> 4, date serial spacing `~180d -> 2 / ~90d -> 4 / ~30d -> 12`, header keywords)!
 *    6. Per-$100-par quote tolerance scaling (`0.02` when `sheetScale === 1 && principal <= 1000`), zero-coupon fallback, Day-0 `endCv` rate-order check, combined Unamortized Discount+DIC rollforward, `disc+dic === totalAmort` tie-out, and blank-label/Grand Total row guards!
 *  - Path B (Multi-Period Columnar SEC 10-K Debt Footnote — runs even below Path A on the same sheet!):
 *    7. Chronological sorting (fixes reverse-chronological `FY 2025 | FY 2024` 10-K columns!), multi-tranche `Total` row preference, full `EIR_CARRYING_VALUE_PROOF` + `EIR_AMORTIZATION_BRIDGE` + `EIR_ROLLFORWARD_PROOF` + Opening Carryforward proofs, and strict non-activation on standalone Balance Sheets without `PRINCIPAL && NET_CV`!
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

export type DebtAmortCheckKind =
  | "EIR_CARRYING_VALUE_PROOF"
  | "EIR_INTEREST_EXPENSE_PROOF"
  | "EIR_AMORTIZATION_BRIDGE"
  | "EIR_ROLLFORWARD_PROOF"
  | "EIR_MATURITY_PAR_PROOF"
  | "EIR_EVAL_ERROR";

export interface DebtAmortCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface DebtAmortAuditCheck {
  id: string;
  kind: DebtAmortCheckKind;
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
  refs: DebtAmortCellRef[];
}

export interface DebtAmortPeriodRow {
  sheet: string;
  currency: string;
  period: string;
  periodIndex: number;
  principalFace?: number;
  begCarryingValue?: number;
  cashCoupon?: number;
  effectiveInterest?: number;
  discountAmort?: number;
  dicAmort?: number;
  premiumAmort?: number;
  totalAmort?: number;
  principalRepayment?: number;
  endUnamortDiscount?: number;
  endUnamortDic?: number;
  endUnamortPremium?: number;
  endCarryingValue?: number;
  refs: DebtAmortCellRef[];
}

export interface DebtAmortAuditMetrics {
  standardLabel: string;
  hasEirTable: boolean;
  hasFootnoteSchedule: boolean;
  periodCount: number;
  periodsPerYear?: number;
  statedCouponRate?: number;
  effectiveInterestRate?: number;
  latestPrincipalFace?: number;
  latestPrincipalFaceCurrency?: string;
  latestNetCarryingValue?: number;
  latestNetCarryingValueCurrency?: string;
  latestUnamortizedNet?: number;
  latestUnamortizedNetCurrency?: string;
}

export interface DebtAmortAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: DebtAmortAuditMetrics;
  schedule: DebtAmortPeriodRow[];
  checks: DebtAmortAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface DebtAmortAuditOptions {
  materiality?: number;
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

function isLikelyPeriodHeader(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 48) return false;
  if (parsePureTemporalPeriod(t) !== null) return true;
  if (/^(?:fy\s*\d{2,4}|20\d{2}|19\d{2}|q[1-4]\s*['’-]?\d{2,4}|[1-4]q\s*\d{2,4}|h[12]\s*['’-]?\d{2,4}|ytd|ltm|current\s+period|prior\s+period)$/i.test(t)) {
    return true;
  }
  return false;
}

function normalizeRateDecimal(raw: number, numFmt?: string): number {
  if (isPercentFormatCode(numFmt)) return raw;
  return Math.abs(raw) > 1 ? raw / 100 : raw;
}

interface EirParams {
  principalFace?: { value: number; ref: DebtAmortCellRef };
  couponRate?: { value: number; ref: DebtAmortCellRef };
  effectiveRate?: { value: number; ref: DebtAmortCellRef };
  periodsPerYear: number;
  freqExplicit: boolean;
  paramRows: Set<number>;
}

function extractSheetEirParams(
  grid: Map<string, XlsxCellModel>,
  maxRow: number,
  maxCol: number,
  sheetName: string,
  sheetScale: number,
  bannerText: string,
  pushErr: (cell: XlsxCellModel, label: string, err: string) => void,
): EirParams {
  let periodsPerYear = 1;
  let freqExplicit = false;
  if (/\b(?:semi[\s-]*annual|semiannual|twice\s+yearly)\b/i.test(bannerText)) {
    periodsPerYear = 2;
    freqExplicit = true;
  } else if (/\bquarterly\b/i.test(bannerText)) {
    periodsPerYear = 4;
    freqExplicit = true;
  } else if (/\bmonthly\b/i.test(bannerText)) {
    periodsPerYear = 12;
    freqExplicit = true;
  }

  let principalFace: EirParams["principalFace"];
  let couponRate: EirParams["couponRate"];
  let effectiveRate: EirParams["effectiveRate"];
  const paramRows = new Set<number>();

  for (let r = 1; r <= Math.min(maxRow, 20); r++) {
    for (let c = 1; c <= Math.min(maxCol - 1, 8); c++) {
      const lblCell = grid.get(`${r}:${c}`);
      const lbl = lblCell ? getStringFromCell(lblCell) : "";
      if (!lbl) continue;
      const valCell = grid.get(`${r}:${c + 1}`);
      if (!valCell) continue;

      const low = lbl.toLowerCase();
      const err = getCellErrorString(valCell);

      if (/\b(?:face\s+value|par\s+value|principal\s+(?:amount|face\s+value)|stated\s+principal|bond\s+principal)\b/i.test(low)) {
        if (err) {
          pushErr(valCell, lbl, err);
          paramRows.add(r);
          continue;
        }
        const n = getNumericFromCell(valCell);
        if (n !== null && !principalFace) {
          const rSc = detectUnitScaleFromText(lbl);
          principalFace = {
            value: n * (rSc !== 1 ? rSc : sheetScale),
            ref: { sheet: sheetName, address: valCell.address, label: lbl },
          };
          paramRows.add(r);
        }
      } else if (/\b(?:stated\s+coupon|coupon\s+rate|nominal\s+(?:interest\s+)?rate|contractual\s+rate|stated\s+rate)\b/i.test(low)) {
        if (err) {
          pushErr(valCell, lbl, err);
          paramRows.add(r);
          continue;
        }
        const n = getNumericFromCell(valCell);
        if (n !== null && !couponRate) {
          couponRate = {
            value: normalizeRateDecimal(n, valCell.numFmt),
            ref: { sheet: sheetName, address: valCell.address, label: lbl },
          };
          paramRows.add(r);
        }
      } else if (/\b(?:effective\s+interest\s+rate|effective\s+rate|\beir\b|market\s+yield|yield\s+to\s+maturity|\bytm\b|effective\s+yield)\b/i.test(low)) {
        if (err) {
          pushErr(valCell, lbl, err);
          paramRows.add(r);
          continue;
        }
        const n = getNumericFromCell(valCell);
        if (n !== null && !effectiveRate) {
          effectiveRate = {
            value: normalizeRateDecimal(n, valCell.numFmt),
            ref: { sheet: sheetName, address: valCell.address, label: lbl },
          };
          paramRows.add(r);
        }
      } else if (/\b(?:payment\s+frequency|payments?\s+per\s+year|periods?\s+per\s+year|compounding|coupon\s+frequency)\b/i.test(low)) {
        const n = getNumericFromCell(valCell);
        const s = getStringFromCell(valCell).toLowerCase();
        if (n !== null && (n === 1 || n === 2 || n === 4 || n === 12)) {
          periodsPerYear = n;
          freqExplicit = true;
          paramRows.add(r);
        } else if (/\b(?:semi[\s-]*annual|semiannual)\b/.test(s)) {
          periodsPerYear = 2;
          freqExplicit = true;
          paramRows.add(r);
        } else if (/\bquarterly\b/.test(s)) {
          periodsPerYear = 4;
          freqExplicit = true;
          paramRows.add(r);
        } else if (/\bmonthly\b/.test(s)) {
          periodsPerYear = 12;
          freqExplicit = true;
          paramRows.add(r);
        } else if (/\bannual\b/.test(s)) {
          periodsPerYear = 1;
          freqExplicit = true;
          paramRows.add(r);
        }
      }
    }
  }

  return { principalFace, couponRate, effectiveRate, periodsPerYear, freqExplicit, paramRows };
}

type EirColRole =
  | "PERIOD"
  | "BEG_PRINCIPAL"
  | "PRINCIPAL"
  | "BEG_CV"
  | "CASH_COUPON"
  | "EFF_INT"
  | "DISC_AMORT"
  | "DIC_AMORT"
  | "PREM_AMORT"
  | "TOTAL_AMORT"
  | "PRINCIPAL_REPAY"
  | "END_UNAMORT_DISC"
  | "END_UNAMORT_DIC"
  | "END_UNAMORT_PREM"
  | "END_CV";

interface EirTableLayout {
  headerRow: number;
  periodCol: number;
  periodHeaderLabel: string;
  cols: Partial<Record<EirColRole, { col: number; label: string }>>;
}

function classifyEirColHeader(s: string): EirColRole | null {
  const l = s.toLowerCase().trim();
  // RT41-13: Only reject pure rate/percentage columns — allow "(6%)" inside dollar titles like "Cash Coupon (6%)"!
  if (!l || /\brate\b|^\s*%|%\s*$/i.test(l)) return null;

  if (/^(?:period|payment\s+period|date|payment\s+date|year|quarter|month|semi[\s-]*annual\s+period|#)$/i.test(l)) {
    return "PERIOD";
  }
  if (/\b(?:beginning|opening)\s+(?:net\s+)?(?:carrying\s+(?:value|amount)|book\s+value|debt\s+carrying|balance)\b/i.test(l)) return "BEG_CV";
  if (/\b(?:ending|closing)\s+(?:net\s+)?(?:carrying\s+(?:value|amount)|book\s+value|debt\s+carrying)\b|\bnet\s+carrying\s+(?:value|amount)\b/i.test(l)) return "END_CV";
  if (/\b(?:beginning|opening)\s+principal\b/i.test(l)) return "BEG_PRINCIPAL";
  if (/\b(?:unamortized|remaining)\s+(?:bond\s+|debt\s+|original\s+issue\s+)?(?:discount|\boid\b)\b/i.test(l)) return "END_UNAMORT_DISC";
  if (/\b(?:unamortized|remaining)\s+(?:debt\s+|deferred\s+)?(?:issuance|financing|origination)\s+costs?\b|\bunamortized\s+\bdic\b/i.test(l)) return "END_UNAMORT_DIC";
  if (/\b(?:unamortized|remaining)\s+(?:bond\s+|debt\s+)?premium\b/i.test(l)) return "END_UNAMORT_PREM";
  if (/\b(?:cash\s+(?:coupon|interest)|coupon\s+(?:payment|interest)|stated\s+interest|interest\s+paid)\b/i.test(l)) return "CASH_COUPON";
  if (/\b(?:effective\s+interest(?:\s+expense)?|interest\s+expense(?:\s*\(?eir\)?)?|eir\s+interest)\b/i.test(l)) return "EFF_INT";

  // RT41-01: Compound amortization headers MUST be matched BEFORE single-side DISC_AMORT / DIC_AMORT / PREM_AMORT!
  if (
    /\bdiscount\s*(?:\/|&|and)\s*premium\s+amortization\b|\bdiscount\s*(?:\/|&|and)\s*(?:debt\s+issuance|issuance|financing|dic)(?:\s+costs?)?\s+amortization\b|\btotal\s+amortization\b/i.test(
      l,
    )
  ) {
    return "TOTAL_AMORT";
  }
  if (/\b(?:discount|oid)\s+amortization\b|\bamortization\s+of\s+(?:bond\s+)?(?:discount|oid)\b/i.test(l)) return "DISC_AMORT";
  if (/\b(?:debt\s+issuance\s+cost|issuance\s+cost|financing\s+cost|\bdic\b)\s+amortization\b|\bamortization\s+of\s+(?:debt\s+)?(?:issuance|financing)\s+costs?\b/i.test(l)) {
    return "DIC_AMORT";
  }
  if (/\bpremium\s+amortization\b|\bamortization\s+of\s+(?:bond\s+)?premium\b/i.test(l)) return "PREM_AMORT";
  if (/^amortization(?:\s*\([^)]*\))?$/i.test(l)) return "TOTAL_AMORT";

  // RT41-13: Match "Principal Paid" / "Principal Paydown" / "Principal Retired" as PRINCIPAL_REPAY BEFORE PRINCIPAL!
  if (/\b(?:principal\s+(?:repayment|repayments|payment|payments|paid|paydown|reduction|amortization|retired)|debt\s+repayment|scheduled\s+repayment)\b/i.test(l)) {
    return "PRINCIPAL_REPAY";
  }
  if (/\b(?:ending\s+principal|principal|face\s+value|par\s+value|gross\s+debt|stated\s+principal)\b/i.test(l)) return "PRINCIPAL";
  return null;
}

function detectEirTableLayout(grid: Map<string, XlsxCellModel>, maxRow: number, maxCol: number): EirTableLayout | null {
  for (let r = 1; r <= Math.min(maxRow, 30); r++) {
    const cols: Partial<Record<EirColRole, { col: number; label: string }>> = {};
    let periodCol = 1;
    let periodHeaderLabel = "";
    let numericInRow = 0;

    for (let c = 1; c <= Math.min(maxCol, 24); c++) {
      const cell = grid.get(`${r}:${c}`);
      if (!cell) continue;
      if (getNumericFromCell(cell) !== null) {
        numericInRow += 1;
        continue;
      }
      const s = getStringFromCell(cell);
      if (!s) continue;
      const role = classifyEirColHeader(s);
      if (role === "PERIOD") {
        periodCol = c;
        periodHeaderLabel = s;
      } else if (role && !cols[role]) {
        cols[role] = { col: c, label: s };
      }
    }
    if (numericInRow > 0) continue;

    const hasCv = Boolean(cols.END_CV || cols.BEG_CV);
    const eirSignals = [
      cols.EFF_INT,
      cols.CASH_COUPON,
      cols.DISC_AMORT,
      cols.DIC_AMORT,
      cols.PREM_AMORT,
      cols.TOTAL_AMORT,
      cols.END_UNAMORT_DISC,
      cols.END_UNAMORT_DIC,
      cols.END_UNAMORT_PREM,
    ].filter(Boolean).length;

    if (hasCv && eirSignals >= 2) {
      return { headerRow: r, periodCol, periodHeaderLabel, cols };
    }
  }
  return null;
}

/** RT41-06: Infer payment frequency when not explicitly stated via period header, H1/Q1 labels, or Excel date serial deltas! */
function inferPeriodsPerYear(
  grid: Map<string, XlsxCellModel>,
  layout: EirTableLayout,
  maxRow: number,
): number {
  const hdrLow = layout.periodHeaderLabel.toLowerCase();
  if (/\b(?:semi[\s-]*annual|semiannual)\b/.test(hdrLow)) return 2;
  if (/\bquarter/.test(hdrLow)) return 4;
  if (/\bmonth/.test(hdrLow)) return 12;

  const serials: number[] = [];
  let semiHits = 0;
  let qHits = 0;
  let mHits = 0;
  for (let r = layout.headerRow + 1; r <= Math.min(maxRow, layout.headerRow + 40); r++) {
    const pCell = grid.get(`${r}:${layout.periodCol}`);
    if (!pCell) continue;
    const ps = getStringFromCell(pCell);
    const pn = getNumericFromCell(pCell);
    if (/^(?:grand\s+|sub)?total\b/i.test(ps)) break;
    if (ps) {
      if (/\b(?:h[12]\b|semi[\s-]*annual|6m\b)/i.test(ps)) semiHits += 1;
      if (/\b(?:q[1-4]\b|[1-4]q\b|3m\b)/i.test(ps)) qHits += 1;
      if (/\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\b/i.test(ps) && !/\b(?:dec\s*31|december\s*31|jan\s*1|january\s*1)\b/i.test(ps)) {
        mHits += 1;
      }
    } else if (pn !== null && pn >= 25000 && pn <= 80000) {
      serials.push(pn);
    }
  }
  if (qHits >= 2) return 4;
  if (semiHits >= 2) return 2;
  if (mHits >= 3) return 12;
  if (serials.length >= 2) {
    const diffs: number[] = [];
    for (let i = 1; i < serials.length; i++) {
      const d = Math.abs(serials[i]! - serials[i - 1]!);
      if (d > 5) diffs.push(d);
    }
    if (diffs.length > 0) {
      diffs.sort((a, b) => a - b);
      const med = diffs[Math.floor(diffs.length / 2)]!;
      if (med >= 25 && med <= 35) return 12;
      if (med >= 75 && med <= 105) return 4;
      if (med >= 150 && med <= 210) return 2;
    }
  }
  return 1;
}

type FootnoteRowKey =
  | "PRINCIPAL"
  | "UNAMORT_DISC"
  | "UNAMORT_DIC"
  | "UNAMORT_PREM"
  | "NET_CV"
  | "BEG_CV"
  | "CASH_COUPON"
  | "EFF_INT"
  | "DISC_AMORT"
  | "DIC_AMORT"
  | "PREM_AMORT"
  | "TOTAL_AMORT"
  | "PRINCIPAL_REPAY";

const ADDITIVE_FN_KEYS = new Set<FootnoteRowKey>(["PRINCIPAL_REPAY", "DISC_AMORT", "DIC_AMORT", "PREM_AMORT"]);

function classifyFootnoteRowLabel(label: string): FootnoteRowKey | null {
  const l = label.toLowerCase().trim();
  // RT41-12: Only exclude standalone maturity-date/weighted-avg-maturity rows, NOT "Principal Face Value (Maturity 2030)"!
  if (!l || /\brate\b|\byield\b|^\s*%|%\s*$|\b(?:maturity\s+date|weighted[\s-]*average\s+maturity)\b/i.test(l)) return null;

  if (/\b(?:unamortized|remaining)\s+(?:bond\s+|debt\s+|original\s+issue\s+)?(?:discount|\boid\b)\b/i.test(l)) return "UNAMORT_DISC";
  if (/\b(?:unamortized|remaining)\s+(?:debt\s+|deferred\s+)?(?:issuance|financing|origination)\s+costs?\b|\bunamortized\s+\bdic\b/i.test(l)) return "UNAMORT_DIC";
  if (/\b(?:unamortized|remaining)\s+(?:bond\s+|debt\s+)?premium\b/i.test(l)) return "UNAMORT_PREM";
  if (/\b(?:beginning|opening)\s+(?:net\s+)?(?:debt\s+)?carrying\s+(?:value|amount)\b/i.test(l)) return "BEG_CV";
  if (/\b(?:ending|closing|net|total\s+net)\s+(?:debt\s+)?carrying\s+(?:value|amount)\b|\blong[\s-]*term\s+debt,?\s+net\b/i.test(l)) return "NET_CV";
  if (/\b(?:principal\s+(?:face\s+value|amount|balance)|face\s+value\s+of\s+debt|gross\s+(?:debt|principal)|total\s+principal(?:\s+face\s+value)?)\b/i.test(l)) {
    return "PRINCIPAL";
  }
  if (/\b(?:cash\s+(?:coupon|interest)|coupon\s+(?:payment|interest)|stated\s+interest|interest\s+paid)\b/i.test(l)) return "CASH_COUPON";
  if (/\b(?:effective\s+interest(?:\s+expense)?|interest\s+expense(?:\s*\(?eir\)?)?)\b/i.test(l)) return "EFF_INT";
  if (
    /\bdiscount\s*(?:\/|&|and)\s*premium\s+amortization\b|\bdiscount\s*(?:\/|&|and)\s*(?:debt\s+issuance|issuance|financing|dic)(?:\s+costs?)?\s+amortization\b|\btotal\s+amortization\b/i.test(
      l,
    )
  ) {
    return "TOTAL_AMORT";
  }
  if (/\b(?:discount|oid)\s+amortization\b|\bamortization\s+of\s+(?:bond\s+)?(?:discount|oid)\b/i.test(l)) return "DISC_AMORT";
  if (/\b(?:debt\s+issuance\s+cost|issuance\s+cost|financing\s+cost|\bdic\b)\s+amortization\b|\bamortization\s+of\s+(?:debt\s+)?(?:issuance|financing)\s+costs?\b/i.test(l)) {
    return "DIC_AMORT";
  }
  if (/\bpremium\s+amortization\b|\bamortization\s+of\s+(?:bond\s+)?premium\b/i.test(l)) return "PREM_AMORT";
  if (/^amortization(?:\s*\([^)]*\))?$/i.test(l)) return "TOTAL_AMORT";
  if (/\b(?:principal\s+(?:repayment|repayments|payments?|paid|paydown)|debt\s+repayment)\b/i.test(l)) return "PRINCIPAL_REPAY";
  return null;
}

export function runDebtAmortAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  options: DebtAmortAuditOptions = {},
): DebtAmortAuditReport {
  const sourceName = input.xlsxModel?.fileName ?? input.pdfModel?.fileName ?? "workbook";
  const evaluatedAtIso = new Date().toISOString();
  const hasExplicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 0;

  const emptyReport = (currency = "USD", warnings: string[] = []): DebtAmortAuditReport => ({
    sourceName,
    evaluatedAtIso,
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "ASC 835-30 / IFRS 9",
      hasEirTable: false,
      hasFootnoteSchedule: false,
      periodCount: 0,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  });

  const wb = input.xlsxModel;
  if (!wb || wb.sheets.length === 0) return emptyReport();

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

  const checks: DebtAmortAuditCheck[] = [];
  const schedule: DebtAmortPeriodRow[] = [];
  const warnings: string[] = [];

  const pushCheck = (c: Omit<DebtAmortAuditCheck, "id">) => {
    checks.push({ id: `EIR-${checks.length + 1}`, ...c });
  };

  let primaryCurrency: string | null = null;
  const seenCurrencies = new Set<string>();
  let primaryStandard = "ASC 835-30 / IFRS 9";
  let anySheetMatched = false;
  let hasEirTable = false;
  let hasFootnoteSchedule = false;
  let latestCouponRate: number | undefined;
  let latestEirRate: number | undefined;
  let latestPeriodsPerYear: number | undefined;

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
      if (cell.row <= 5) {
        const st = getStringFromCell(cell);
        if (st) bannerText += st + " ";
      }
    }

    const sheetCurrency = detectCurrency(bannerText) ?? wbCurrency;
    const detScale = detectUnitScaleFromText(bannerText);
    const sheetScale = detScale !== 1 ? detScale : wbScale;
    const mentionsIfrs9 = /\bifrs\s*9\b|\bifrs\b/i.test(bannerText);
    const mentionsAsc835 = /\basc\s*835(?:-30)?\b|\basu\s*2015-03\b/i.test(bannerText);
    const sheetStd =
      mentionsIfrs9 && !mentionsAsc835
        ? "IFRS 9"
        : mentionsAsc835 && !mentionsIfrs9
          ? "ASC 835-30"
          : "ASC 835-30 / IFRS 9";

    const consumedRows = new Set<number>();
    const eirParams = extractSheetEirParams(grid, maxRow, maxCol, sheet.name, sheetScale, bannerText, (cell, label, err) => {
      pushCheck({
        kind: "EIR_EVAL_ERROR",
        accountKey: "EIR_PARAMS",
        sheet: sheet.name,
        title: `Formula Error on Debt Parameter "${label}"`,
        status: "FAIL",
        severity: "RED",
        formattedExpected: "Finite numeric value",
        formattedActual: err,
        detail: `Cell ${sheet.name}!${cell.address} ("${label}") evaluated to Excel error ${err}.`,
        refs: [{ sheet: sheet.name, address: cell.address, label }],
      });
    });

    // RT41-10: Scale default tolerance to magnitude on per-$100-par bond quote schedules (`sheetScale === 1 && principal <= 1000`)!
    const isPer100Quote =
      sheetScale === 1 && eirParams.principalFace !== undefined && eirParams.principalFace.value > 0 && eirParams.principalFace.value <= 1000;
    const moneyTol = hasExplicitMateriality
      ? Math.max(materiality, 1e-6 * sheetScale)
      : isPer100Quote
        ? 0.02
        : Math.max(1, sheetScale * 0.01);

    // ── PATH A: Row-per-Period EIR Amortization Table ──
    const layout = detectEirTableLayout(grid, maxRow, maxCol);
    if (layout) {
      const periodsPerYear = eirParams.freqExplicit
        ? eirParams.periodsPerYear
        : inferPeriodsPerYear(grid, layout, maxRow);

      hasEirTable = true;
      anySheetMatched = true;
      if (primaryCurrency === null) primaryCurrency = sheetCurrency;
      seenCurrencies.add(sheetCurrency);
      if (primaryStandard === "ASC 835-30 / IFRS 9" && sheetStd !== "ASC 835-30 / IFRS 9") {
        primaryStandard = sheetStd;
      }
      if (eirParams.couponRate) latestCouponRate = eirParams.couponRate.value;
      if (eirParams.effectiveRate) latestEirRate = eirParams.effectiveRate.value;
      latestPeriodsPerYear = periodsPerYear;

      consumedRows.add(layout.headerRow);
      for (const pr of eirParams.paramRows) consumedRows.add(pr);

      const colEntries = Object.entries(layout.cols) as Array<[EirColRole, { col: number; label: string }]>;
      let prevEndCv: { value: number; ref: DebtAmortCellRef; period: string } | undefined;
      let prevUnamortDisc: { value: number; ref: DebtAmortCellRef; period: string } | undefined;
      let prevUnamortDic: { value: number; ref: DebtAmortCellRef; period: string } | undefined;
      let prevUnamortPrem: { value: number; ref: DebtAmortCellRef; period: string } | undefined;
      // RT41-05: Lock initial contra-liability sign convention (+1 positive magnitude vs -1 negative contra) per unamortized account!
      let discSignConvention: 1 | -1 | 0 = 0;
      let dicSignConvention: 1 | -1 | 0 = 0;
      let premSignConvention: 1 | -1 | 0 = 0;

      // RT41-02: Track running principal balance across amortizing term loans!
      let runningPrincipal: { value: number; ref: DebtAmortCellRef } | undefined = eirParams.principalFace;
      let initialIssuanceCv: number | undefined;
      let lastRowData: {
        period: string;
        endCv?: { value: number; ref: DebtAmortCellRef };
        endPrincipal?: { value: number; ref: DebtAmortCellRef };
        unamortDisc?: number;
        unamortDic?: number;
        unamortPrem?: number;
      } | undefined;
      let rowHits = 0;

      for (let r = layout.headerRow + 1; r <= Math.min(maxRow, 300); r++) {
        const pCell = grid.get(`${r}:${layout.periodCol}`);
        const pStr = pCell ? getStringFromCell(pCell) : "";
        const pNum = pCell ? getNumericFromCell(pCell) : null;
        const periodLabel = pStr || (pNum !== null ? `Period ${pNum}` : "");

        // RT41-14: Skip summary total rows ("Total", "Grand Total", "Subtotal") at bottom of amortization table!
        if (/^(?:grand\s+|sub)?total\b/i.test(pStr)) {
          consumedRows.add(r);
          break;
        }

        const vals: Partial<Record<EirColRole, { value: number; ref: DebtAmortCellRef; isSumFormula: boolean }>> = {};
        const rowErrRoles = new Set<EirColRole>();
        let anyVal = false;
        let hasSumFormulaFlow = false;

        for (const [role, info] of colEntries) {
          const cell = grid.get(`${r}:${info.col}`);
          if (!cell) continue;
          const err = getCellErrorString(cell);
          if (err) {
            rowErrRoles.add(role);
            anyVal = true;
            pushCheck({
              kind: "EIR_EVAL_ERROR",
              accountKey: `EIR_ROW_${r}_${role}`,
              sheet: sheet.name,
              period: periodLabel || `Row ${r}`,
              title: `Formula Error on ${info.label} (${periodLabel || `Row ${r}`})`,
              status: "FAIL",
              severity: "RED",
              formattedExpected: "Finite numeric value",
              formattedActual: err,
              detail: `Cell ${sheet.name}!${cell.address} ("${info.label}") evaluated to Excel error ${err}.`,
              refs: [{ sheet: sheet.name, address: cell.address, label: `${periodLabel} (${info.label})` }],
            });
            continue;
          }
          const n = getNumericFromCell(cell);
          if (n !== null) {
            anyVal = true;
            const isSum = typeof cell.formula === "string" && /^\s*=?SUM\s*\(/i.test(cell.formula);
            if (isSum && (role === "CASH_COUPON" || role === "EFF_INT" || role === "DISC_AMORT" || role === "TOTAL_AMORT")) {
              hasSumFormulaFlow = true;
            }
            vals[role] = {
              value: n * sheetScale,
              ref: { sheet: sheet.name, address: cell.address, label: `${periodLabel} (${info.label})` },
              isSumFormula: isSum,
            };
          }
        }

        if (!anyVal) {
          if (rowHits > 0) break;
          continue;
        }
        // RT41-14: Stop if blank-label footer row has no Beg/End CV (e.g. blank-label SUM total row!)
        if (!periodLabel && ((!vals.BEG_CV && !vals.END_CV) || hasSumFormulaFlow)) {
          consumedRows.add(r);
          break;
        }
        consumedRows.add(r);
        rowHits += 1;

        const period = periodLabel || `Period ${rowHits}`;
        const begCv = vals.BEG_CV;
        const cashCoupon = vals.CASH_COUPON;
        const effInt = vals.EFF_INT;
        const discAmort = vals.DISC_AMORT;
        const dicAmort = vals.DIC_AMORT;
        const premAmort = vals.PREM_AMORT;
        const totAmort = vals.TOTAL_AMORT;
        const prinRepay = vals.PRINCIPAL_REPAY;
        const endDisc = vals.END_UNAMORT_DISC;
        const endDic = vals.END_UNAMORT_DIC;
        const endPrem = vals.END_UNAMORT_PREM;
        const endCv = vals.END_CV;

        const isIssuanceZeroRow =
          (pNum === 0 || /^(?:0|issuance|origination|day\s*0|t\s*=\s*0|initial)$/i.test(pStr.trim())) &&
          !effInt &&
          !cashCoupon;

        // RT41-02: Compute period Beg Principal (for Cash Coupon) & End Principal (for Carrying Value & Maturity Par)!
        const begPrincipal = vals.BEG_PRINCIPAL ?? runningPrincipal ?? vals.PRINCIPAL;
        const endPrincipal: { value: number; ref: DebtAmortCellRef } | undefined =
          vals.PRINCIPAL ??
          (begPrincipal
            ? {
                value: isIssuanceZeroRow ? begPrincipal.value : Math.max(0, begPrincipal.value - Math.abs(prinRepay?.value ?? 0)),
                ref: prinRepay?.ref ?? begPrincipal.ref,
              }
            : undefined);

        // RT41-15: On Day-0 Issuance row, capture endCv (NOT begCv which may be par!); otherwise capture first non-issuance begCv!
        if (initialIssuanceCv === undefined) {
          if (isIssuanceZeroRow && endCv) initialIssuanceCv = endCv.value;
          else if (!isIssuanceZeroRow && begCv) initialIssuanceCv = begCv.value;
        }

        // Lock sign conventions from first non-zero unamortized balances
        if (discSignConvention === 0 && endDisc && Math.abs(endDisc.value) > moneyTol) {
          discSignConvention = endDisc.value < 0 ? -1 : 1;
        }
        if (dicSignConvention === 0 && endDic && Math.abs(endDic.value) > moneyTol) {
          dicSignConvention = endDic.value < 0 ? -1 : 1;
        }
        if (premSignConvention === 0 && endPrem && Math.abs(endPrem.value) > moneyTol) {
          premSignConvention = endPrem.value < 0 ? -1 : 1;
        }

        const rowRefs = Object.values(vals).map((v) => v.ref);
        schedule.push({
          sheet: sheet.name,
          currency: sheetCurrency,
          period,
          periodIndex: schedule.length,
          principalFace: endPrincipal?.value ?? begPrincipal?.value,
          begCarryingValue: begCv?.value,
          cashCoupon: cashCoupon?.value,
          effectiveInterest: effInt?.value,
          discountAmort: discAmort?.value,
          dicAmort: dicAmort?.value,
          premiumAmort: premAmort?.value,
          totalAmort: totAmort?.value,
          principalRepayment: prinRepay?.value,
          endUnamortDiscount: endDisc?.value,
          endUnamortDic: endDic?.value,
          endUnamortPremium: endPrem?.value,
          endCarryingValue: endCv?.value,
          refs: rowRefs,
        });

        const hasErr = (...roles: EirColRole[]) => roles.some((rl) => rowErrRoles.has(rl));

        // 1. Check 1: ASC 835-30 Net Carrying Value Bridge (`End Principal − |Unamort Disc| − |Unamort DIC| + |Unamort Prem| === Ending Carrying Value`)
        if (
          !hasErr("PRINCIPAL", "BEG_PRINCIPAL", "PRINCIPAL_REPAY", "END_UNAMORT_DISC", "END_UNAMORT_DIC", "END_UNAMORT_PREM", "END_CV") &&
          endPrincipal &&
          endCv &&
          (endDisc || endDic || endPrem)
        ) {
          const expCv =
            endPrincipal.value -
            Math.abs(endDisc?.value ?? 0) -
            Math.abs(endDic?.value ?? 0) +
            Math.abs(endPrem?.value ?? 0);
          const diff = Math.abs(endCv.value - expCv);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "EIR_CARRYING_VALUE_PROOF",
            accountKey: `EIR_CV_${r}`,
            sheet: sheet.name,
            period,
            title: ok
              ? `ASC 835-30 Net Carrying Value Proof (${period})`
              : `ASC 835-30 Net Carrying Value Break (${period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: expCv,
            actualValue: endCv.value,
            formattedExpected: fmtCurrency(expCv, sheetCurrency),
            formattedActual: fmtCurrency(endCv.value, sheetCurrency),
            detail: ok
              ? `Principal (${fmtCurrency(endPrincipal.value, sheetCurrency)}) net of unamortized discount/DIC/premium ties to Net Carrying Value (${fmtCurrency(endCv.value, sheetCurrency)}).`
              : `Expected Net Carrying Value ${fmtCurrency(expCv, sheetCurrency)}, but schedule reports ${fmtCurrency(endCv.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
            refs: [endPrincipal.ref, endDisc?.ref, endDic?.ref, endPrem?.ref, endCv.ref].filter(
              (x): x is DebtAmortCellRef => Boolean(x),
            ),
          });
        }

        if (!isIssuanceZeroRow) {
          // 2A. Effective Interest Expense Proof (`Beg CV * EIR / periodsPerYear === Effective Interest`)
          if (!hasErr("BEG_CV", "EFF_INT") && begCv && effInt && eirParams.effectiveRate) {
            const expEff = begCv.value * (eirParams.effectiveRate.value / periodsPerYear);
            const diff = Math.abs(effInt.value - expEff);
            const ok = diff <= moneyTol;
            pushCheck({
              kind: "EIR_INTEREST_EXPENSE_PROOF",
              accountKey: `EIR_EFF_INT_${r}`,
              sheet: sheet.name,
              period,
              title: ok ? `Effective Interest Expense Proof (${period})` : `Effective Interest Expense Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expEff,
              actualValue: effInt.value,
              formattedExpected: fmtCurrency(expEff, sheetCurrency),
              formattedActual: fmtCurrency(effInt.value, sheetCurrency),
              detail: ok
                ? `Beg Carrying Value (${fmtCurrency(begCv.value, sheetCurrency)}) × ${(eirParams.effectiveRate.value * 100).toFixed(3)}%/${periodsPerYear} ties to Effective Interest (${fmtCurrency(effInt.value, sheetCurrency)}).`
                : `Expected Effective Interest ${fmtCurrency(expEff, sheetCurrency)}, but schedule reports ${fmtCurrency(effInt.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
              refs: [begCv.ref, eirParams.effectiveRate.ref, effInt.ref],
            });
          }

          // 2B. Cash Coupon Proof (`Beg Principal * Stated Coupon / periodsPerYear === Cash Coupon`)
          if (!hasErr("PRINCIPAL", "BEG_PRINCIPAL", "CASH_COUPON") && begPrincipal && cashCoupon && eirParams.couponRate) {
            const expCoup = begPrincipal.value * (eirParams.couponRate.value / periodsPerYear);
            const diff = Math.abs(Math.abs(cashCoupon.value) - Math.abs(expCoup));
            const ok = diff <= moneyTol;
            pushCheck({
              kind: "EIR_INTEREST_EXPENSE_PROOF",
              accountKey: `EIR_COUPON_${r}`,
              sheet: sheet.name,
              period,
              title: ok ? `Cash Coupon Interest Proof (${period})` : `Cash Coupon Interest Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expCoup,
              actualValue: Math.abs(cashCoupon.value),
              formattedExpected: fmtCurrency(expCoup, sheetCurrency),
              formattedActual: fmtCurrency(Math.abs(cashCoupon.value), sheetCurrency),
              detail: ok
                ? `Beg Principal (${fmtCurrency(begPrincipal.value, sheetCurrency)}) × ${(eirParams.couponRate.value * 100).toFixed(3)}%/${periodsPerYear} ties to Cash Coupon (${fmtCurrency(Math.abs(cashCoupon.value), sheetCurrency)}).`
                : `Expected Cash Coupon ${fmtCurrency(expCoup, sheetCurrency)}, but schedule reports ${fmtCurrency(Math.abs(cashCoupon.value), sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
              refs: [begPrincipal.ref, eirParams.couponRate.ref, cashCoupon.ref],
            });
          }

          // RT41-15: If discAmort, dicAmort, AND totAmort all exist on the same row, verify component sum === totalAmort!
          if (!hasErr("DISC_AMORT", "DIC_AMORT", "PREM_AMORT", "TOTAL_AMORT") && totAmort && (discAmort || dicAmort || premAmort)) {
            const compNet = Math.abs(discAmort?.value ?? 0) + Math.abs(dicAmort?.value ?? 0) - Math.abs(premAmort?.value ?? 0);
            const totVal = totAmort.value;
            const diff = Math.abs(totVal - compNet);
            const ok = diff <= moneyTol;
            pushCheck({
              kind: "EIR_AMORTIZATION_BRIDGE",
              accountKey: `EIR_AMORT_COMP_${r}`,
              sheet: sheet.name,
              period,
              title: ok ? `Amortization Component Sum Proof (${period})` : `Amortization Component Sum Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: compNet,
              actualValue: totVal,
              formattedExpected: fmtCurrency(compNet, sheetCurrency),
              formattedActual: fmtCurrency(totVal, sheetCurrency),
              detail: ok
                ? `Component amortizations (${fmtCurrency(compNet, sheetCurrency)}) tie to Total Amortization (${fmtCurrency(totVal, sheetCurrency)}).`
                : `Component amortizations sum to ${fmtCurrency(compNet, sheetCurrency)}, but Total Amortization reports ${fmtCurrency(totVal, sheetCurrency)}.`,
              refs: [discAmort?.ref, dicAmort?.ref, premAmort?.ref, totAmort.ref].filter((x): x is DebtAmortCellRef => Boolean(x)),
            });
          }

          // 3. RT41-03 + RT41-04 + RT41-15: EIR Amortization Bridge (handles Discount, DIC, Premium, Premium+DIC, Zero-Coupon & positive-or-signed TOTAL_AMORT!)
          const isPurePremiumBond = Boolean(
            (premAmort || (endPrem && !endDisc && !endDic)) &&
              !discAmort &&
              !dicAmort &&
              effInt &&
              (cashCoupon ? Math.abs(effInt.value) + moneyTol < Math.abs(cashCoupon.value) : false),
          );
          const hasZeroCouponFallback = !cashCoupon && eirParams.couponRate !== undefined && eirParams.couponRate.value === 0;
          if (
            !hasErr("EFF_INT", "CASH_COUPON", "DISC_AMORT", "DIC_AMORT", "PREM_AMORT", "TOTAL_AMORT") &&
            effInt &&
            (cashCoupon || hasZeroCouponFallback) &&
            (totAmort || discAmort || dicAmort || premAmort)
          ) {
            const effMag = Math.abs(effInt.value);
            const coupMag = cashCoupon ? Math.abs(cashCoupon.value) : 0;
            // Net carrying-value amortization impact = Effective Interest - Cash Coupon (positive for Discount/DIC, negative for Premium!)
            const expNetDelta = effMag - coupMag;
            let actNetDelta: number;
            if (totAmort) {
              // RT41-04: On a pure Premium bond (`effMag < coupMag`), accept positive magnitude (+1.68) OR signed negative (-1.68)!
              actNetDelta =
                isPurePremiumBond && totAmort.value > moneyTol ? -totAmort.value : totAmort.value;
            } else {
              // RT41-03: ALWAYS combine ALL present components with their economic signs (`|disc| + |dic| - |prem|`)!
              actNetDelta =
                Math.abs(discAmort?.value ?? 0) +
                Math.abs(dicAmort?.value ?? 0) -
                Math.abs(premAmort?.value ?? 0);
            }
            const diff = Math.abs(actNetDelta - expNetDelta);
            const ok = diff <= moneyTol;
            const labelMode = isPurePremiumBond ? "Bond Premium" : "Discount / DIC";
            const dispExp = isPurePremiumBond ? Math.abs(expNetDelta) : expNetDelta;
            const dispAct = isPurePremiumBond ? Math.abs(actNetDelta) : actNetDelta;
            pushCheck({
              kind: "EIR_AMORTIZATION_BRIDGE",
              accountKey: `EIR_AMORT_${r}`,
              sheet: sheet.name,
              period,
              title: ok ? `${labelMode} Amortization Proof (${period})` : `${labelMode} Amortization Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: dispExp,
              actualValue: dispAct,
              formattedExpected: fmtCurrency(dispExp, sheetCurrency),
              formattedActual: fmtCurrency(dispAct, sheetCurrency),
              detail: ok
                ? `${isPurePremiumBond ? "Cash Coupon − Effective Interest" : "Effective Interest − Cash Coupon"} (${fmtCurrency(dispExp, sheetCurrency)}) ties to periodic amortization (${fmtCurrency(dispAct, sheetCurrency)}).`
                : `Expected periodic amortization ${fmtCurrency(dispExp, sheetCurrency)}, but schedule reports ${fmtCurrency(dispAct, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
              refs: [effInt.ref, cashCoupon?.ref, totAmort?.ref, discAmort?.ref, dicAmort?.ref, premAmort?.ref].filter(
                (x): x is DebtAmortCellRef => Boolean(x),
              ),
            });
          }

          // 4A. Carrying Value Rollforward Proof (`Beg CV + Net Amort Delta - Principal Repaid === End CV`)
          if (
            !hasErr("BEG_CV", "END_CV", "DISC_AMORT", "DIC_AMORT", "PREM_AMORT", "TOTAL_AMORT", "PRINCIPAL_REPAY") &&
            begCv &&
            endCv &&
            (totAmort || discAmort || dicAmort || premAmort || prinRepay)
          ) {
            const netAmortDelta = totAmort
              ? isPurePremiumBond && totAmort.value > moneyTol
                ? -totAmort.value
                : totAmort.value
              : Math.abs(discAmort?.value ?? 0) + Math.abs(dicAmort?.value ?? 0) - Math.abs(premAmort?.value ?? 0);
            const expEndCv = begCv.value + netAmortDelta - Math.abs(prinRepay?.value ?? 0);
            const diff = Math.abs(endCv.value - expEndCv);
            const ok = diff <= moneyTol;
            pushCheck({
              kind: "EIR_ROLLFORWARD_PROOF",
              accountKey: `EIR_CV_RF_${r}`,
              sheet: sheet.name,
              period,
              title: ok ? `Carrying Value Rollforward (${period})` : `Carrying Value Rollforward Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expEndCv,
              actualValue: endCv.value,
              formattedExpected: fmtCurrency(expEndCv, sheetCurrency),
              formattedActual: fmtCurrency(endCv.value, sheetCurrency),
              detail: ok
                ? `Beg Carrying Value (${fmtCurrency(begCv.value, sheetCurrency)}) + Amortization (${fmtCurrency(netAmortDelta, sheetCurrency)})${prinRepay ? ` − Principal Repaid (${fmtCurrency(Math.abs(prinRepay.value), sheetCurrency)})` : ""} ties to Ending Carrying Value (${fmtCurrency(endCv.value, sheetCurrency)}).`
                : `Expected Ending Carrying Value ${fmtCurrency(expEndCv, sheetCurrency)}, but schedule reports ${fmtCurrency(endCv.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
              refs: [begCv.ref, totAmort?.ref, discAmort?.ref, dicAmort?.ref, premAmort?.ref, prinRepay?.ref, endCv.ref].filter(
                (x): x is DebtAmortCellRef => Boolean(x),
              ),
            });
          }

          // 4B. Opening Carryforward (`Prior Ending Carrying Value === Next Beginning Carrying Value`)
          if (!hasErr("BEG_CV") && prevEndCv && begCv) {
            const diff = Math.abs(begCv.value - prevEndCv.value);
            const ok = diff <= moneyTol;
            pushCheck({
              kind: "EIR_ROLLFORWARD_PROOF",
              accountKey: `EIR_CARRY_${r}`,
              sheet: sheet.name,
              period,
              title: ok
                ? `Carrying Value Opening Carryforward (${prevEndCv.period} -> ${period})`
                : `Carrying Value Opening Carryforward Break (${prevEndCv.period} -> ${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: prevEndCv.value,
              actualValue: begCv.value,
              formattedExpected: fmtCurrency(prevEndCv.value, sheetCurrency),
              formattedActual: fmtCurrency(begCv.value, sheetCurrency),
              detail: ok
                ? `Prior Ending Carrying Value (${fmtCurrency(prevEndCv.value, sheetCurrency)}) carries cleanly into ${period}.`
                : `Prior Ending Carrying Value (${fmtCurrency(prevEndCv.value, sheetCurrency)}) does not match Beginning Carrying Value (${fmtCurrency(begCv.value, sheetCurrency)}).`,
              refs: [prevEndCv.ref, begCv.ref],
            });
          }

          // 4C. RT41-05: Sign-Convention-Aware Unamortized Discount / DIC / Premium Rollforwards & Over-Amortization Guards!
          const checkUnamortRf = (
            labelName: string,
            signConv: 1 | -1 | 0,
            prevU: { value: number; ref: DebtAmortCellRef; period: string } | undefined,
            curU: { value: number; ref: DebtAmortCellRef } | undefined,
            amort: { value: number; ref: DebtAmortCellRef } | undefined,
          ) => {
            if (!curU) return;
            // Enforce sign-convention crossing guard (positive cannot cross < 0; negative contra-liability cannot cross > 0!)
            if (signConv === 1 && prevU && prevU.value >= -moneyTol && curU.value < -moneyTol) {
              pushCheck({
                kind: "EIR_ROLLFORWARD_PROOF",
                accountKey: `EIR_NEG_${labelName}_${r}`,
                sheet: sheet.name,
                period,
                title: `Over-Amortized Negative ${labelName} (${period})`,
                status: "FAIL",
                severity: "RED",
                expectedValue: 0,
                actualValue: curU.value,
                formattedExpected: `>= ${fmtCurrency(0, sheetCurrency)}`,
                formattedActual: fmtCurrency(curU.value, sheetCurrency),
                detail: `${labelName} (${fmtCurrency(curU.value, sheetCurrency)}) dropped below zero — cumulative amortization exceeds original balance.`,
                refs: [curU.ref],
              });
            } else if (signConv === -1 && prevU && prevU.value <= moneyTol && curU.value > moneyTol) {
              pushCheck({
                kind: "EIR_ROLLFORWARD_PROOF",
                accountKey: `EIR_NEG_${labelName}_${r}`,
                sheet: sheet.name,
                period,
                title: `Over-Amortized Sign-Reversed ${labelName} (${period})`,
                status: "FAIL",
                severity: "RED",
                expectedValue: 0,
                actualValue: curU.value,
                formattedExpected: `<= ${fmtCurrency(0, sheetCurrency)}`,
                formattedActual: fmtCurrency(curU.value, sheetCurrency),
                detail: `Negative contra-liability ${labelName} (${fmtCurrency(curU.value, sheetCurrency)}) crossed zero into positive territory — sign reversal or over-amortization.`,
                refs: [curU.ref],
              });
            }

            if (prevU && amort) {
              const effSign = signConv !== 0 ? signConv : prevU.value < -moneyTol ? -1 : 1;
              // For positive magnitude (+1): End = Prev - |Amort|; For negative contra-liability (-1): End = Prev + |Amort|!
              const expSigned = effSign === -1 ? prevU.value + Math.abs(amort.value) : prevU.value - Math.abs(amort.value);
              const diff = Math.abs(curU.value - expSigned);
              const ok = diff <= moneyTol;
              pushCheck({
                kind: "EIR_ROLLFORWARD_PROOF",
                accountKey: `EIR_UNAMORT_${labelName}_${r}`,
                sheet: sheet.name,
                period,
                title: ok ? `${labelName} Rollforward (${period})` : `${labelName} Rollforward Break (${period})`,
                status: ok ? "PASS" : "FAIL",
                severity: ok ? "GREEN" : "RED",
                expectedValue: expSigned,
                actualValue: curU.value,
                formattedExpected: fmtCurrency(expSigned, sheetCurrency),
                formattedActual: fmtCurrency(curU.value, sheetCurrency),
                detail: ok
                  ? `Prior ${labelName} (${fmtCurrency(prevU.value, sheetCurrency)}) amortized by ${fmtCurrency(Math.abs(amort.value), sheetCurrency)} ties to Ending (${fmtCurrency(curU.value, sheetCurrency)}).`
                  : `Expected Ending ${labelName} ${fmtCurrency(expSigned, sheetCurrency)}, but schedule reports ${fmtCurrency(curU.value, sheetCurrency)}.`,
                refs: [prevU.ref, amort.ref, curU.ref],
              });
            }
          };

          if (!hasErr("END_UNAMORT_DISC", "DISC_AMORT", "TOTAL_AMORT")) {
            checkUnamortRf(
              "Unamortized Discount",
              discSignConvention,
              prevUnamortDisc,
              endDisc,
              discAmort ?? (!endDic && !endPrem ? totAmort : undefined),
            );
          }
          if (!hasErr("END_UNAMORT_DIC", "DIC_AMORT", "TOTAL_AMORT")) {
            checkUnamortRf(
              "Unamortized Debt Issuance Costs",
              dicSignConvention,
              prevUnamortDic,
              endDic,
              dicAmort ?? (!endDisc && !endPrem ? totAmort : undefined),
            );
          }
          // RT41-04: Pass totAmort fallback to Unamortized Premium rollforward when only Premium + TOTAL_AMORT exist!
          if (!hasErr("END_UNAMORT_PREM", "PREM_AMORT", "TOTAL_AMORT")) {
            checkUnamortRf(
              "Unamortized Premium",
              premSignConvention,
              prevUnamortPrem,
              endPrem,
              premAmort ?? (!endDisc && !endDic ? totAmort : undefined),
            );
          }

          // RT41-15: Combined Unamortized Discount + DIC rollforward when BOTH exist with a single TOTAL_AMORT column!
          if (
            !hasErr("END_UNAMORT_DISC", "END_UNAMORT_DIC", "TOTAL_AMORT") &&
            prevUnamortDisc &&
            prevUnamortDic &&
            endDisc &&
            endDic &&
            totAmort &&
            !discAmort &&
            !dicAmort
          ) {
            const prevComb = Math.abs(prevUnamortDisc.value) + Math.abs(prevUnamortDic.value);
            const curComb = Math.abs(endDisc.value) + Math.abs(endDic.value);
            const expComb = prevComb - Math.abs(totAmort.value);
            const diff = Math.abs(curComb - expComb);
            const ok = diff <= moneyTol;
            pushCheck({
              kind: "EIR_ROLLFORWARD_PROOF",
              accountKey: `EIR_UNAMORT_COMB_${r}`,
              sheet: sheet.name,
              period,
              title: ok
                ? `Combined Unamortized Discount & DIC Rollforward (${period})`
                : `Combined Unamortized Discount & DIC Rollforward Break (${period})`,
              status: ok ? "PASS" : "FAIL",
              severity: ok ? "GREEN" : "RED",
              expectedValue: expComb,
              actualValue: curComb,
              formattedExpected: fmtCurrency(expComb, sheetCurrency),
              formattedActual: fmtCurrency(curComb, sheetCurrency),
              detail: ok
                ? `Prior Combined Discount + DIC (${fmtCurrency(prevComb, sheetCurrency)}) − Total Amortization (${fmtCurrency(Math.abs(totAmort.value), sheetCurrency)}) ties to Ending (${fmtCurrency(curComb, sheetCurrency)}).`
                : `Expected Combined Unamortized Discount & DIC ${fmtCurrency(expComb, sheetCurrency)}, but schedule reports ${fmtCurrency(curComb, sheetCurrency)}.`,
              refs: [prevUnamortDisc.ref, prevUnamortDic.ref, totAmort.ref, endDisc.ref, endDic.ref],
            });
          }
        }

        if (endPrincipal) runningPrincipal = endPrincipal;
        if (endCv) prevEndCv = { value: endCv.value, ref: endCv.ref, period };
        if (endDisc) prevUnamortDisc = { value: endDisc.value, ref: endDisc.ref, period };
        if (endDic) prevUnamortDic = { value: endDic.value, ref: endDic.ref, period };
        if (endPrem) prevUnamortPrem = { value: endPrem.value, ref: endPrem.ref, period };
        lastRowData = {
          period,
          endCv,
          endPrincipal,
          unamortDisc: endDisc?.value,
          unamortDic: endDic?.value,
          unamortPrem: endPrem?.value,
        };
      }

      // 5A. RT41-02: Maturity Par Convergence Check compares final Ending CV against remaining Ending Principal (`0` for fully amortizing term loans, par for bullet bonds!)
      if (lastRowData?.endCv && lastRowData.endPrincipal) {
        const remUnamort =
          Math.abs(lastRowData.unamortDisc ?? 0) +
          Math.abs(lastRowData.unamortDic ?? 0) +
          Math.abs(lastRowData.unamortPrem ?? 0);
        const isFinalMaturity =
          /\bmaturity\b/i.test(lastRowData.period) ||
          ((lastRowData.unamortDisc !== undefined || lastRowData.unamortDic !== undefined || lastRowData.unamortPrem !== undefined) &&
            remUnamort <= moneyTol);
        if (isFinalMaturity) {
          const diff = Math.abs(lastRowData.endCv.value - lastRowData.endPrincipal.value);
          const ok = diff <= moneyTol;
          pushCheck({
            kind: "EIR_MATURITY_PAR_PROOF",
            accountKey: "EIR_MATURITY_PAR",
            sheet: sheet.name,
            period: lastRowData.period,
            title: ok ? `Maturity Par Convergence Proof (${lastRowData.period})` : `Maturity Par Convergence Break (${lastRowData.period})`,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "GREEN" : "RED",
            expectedValue: lastRowData.endPrincipal.value,
            actualValue: lastRowData.endCv.value,
            formattedExpected: fmtCurrency(lastRowData.endPrincipal.value, sheetCurrency),
            formattedActual: fmtCurrency(lastRowData.endCv.value, sheetCurrency),
            detail: ok
              ? `Final Ending Net Carrying Value (${fmtCurrency(lastRowData.endCv.value, sheetCurrency)}) converges exactly to Remaining Principal (${fmtCurrency(lastRowData.endPrincipal.value, sheetCurrency)}) at maturity.`
              : `At maturity (${lastRowData.period}), Ending Net Carrying Value (${fmtCurrency(lastRowData.endCv.value, sheetCurrency)}) does not equal Remaining Principal (${fmtCurrency(lastRowData.endPrincipal.value, sheetCurrency)}).`,
            refs: [lastRowData.endPrincipal.ref, lastRowData.endCv.ref],
          });
        }
      }

      // 5B. RT41-15: Economic Rate Order Check uses `initialIssuanceCv` (Day-0 End CV or Year-1 Beg CV)!
      if (eirParams.effectiveRate && eirParams.couponRate && eirParams.principalFace && initialIssuanceCv !== undefined) {
        const issuedAtDiscount = initialIssuanceCv < eirParams.principalFace.value - moneyTol;
        const issuedAtPremium = initialIssuanceCv > eirParams.principalFace.value + moneyTol;
        const eir = eirParams.effectiveRate.value;
        const coup = eirParams.couponRate.value;
        if (issuedAtDiscount && eir < coup - 1e-6) {
          pushCheck({
            kind: "EIR_MATURITY_PAR_PROOF",
            accountKey: "EIR_RATE_ORDER",
            sheet: sheet.name,
            title: `ASC 835-30 Discount Bond EIR Below Stated Coupon Watch`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: coup,
            actualValue: eir,
            formattedExpected: `> ${(coup * 100).toFixed(2)}%`,
            formattedActual: `${(eir * 100).toFixed(2)}%`,
            detail: `Debt was issued below par (${fmtCurrency(initialIssuanceCv, sheetCurrency)} < ${fmtCurrency(eirParams.principalFace.value, sheetCurrency)}), yet Effective Interest Rate (${(eir * 100).toFixed(2)}%) is lower than Stated Coupon (${(coup * 100).toFixed(2)}%).`,
            refs: [eirParams.effectiveRate.ref, eirParams.couponRate.ref],
          });
        } else if (issuedAtPremium && eir > coup + 1e-6) {
          pushCheck({
            kind: "EIR_MATURITY_PAR_PROOF",
            accountKey: "EIR_RATE_ORDER",
            sheet: sheet.name,
            title: `ASC 835-30 Premium Bond EIR Above Stated Coupon Watch`,
            status: "WARNING",
            severity: "AMBER",
            expectedValue: coup,
            actualValue: eir,
            formattedExpected: `< ${(coup * 100).toFixed(2)}%`,
            formattedActual: `${(eir * 100).toFixed(2)}%`,
            detail: `Debt was issued above par (${fmtCurrency(initialIssuanceCv, sheetCurrency)} > ${fmtCurrency(eirParams.principalFace.value, sheetCurrency)}), yet Effective Interest Rate (${(eir * 100).toFixed(2)}%) exceeds Stated Coupon (${(coup * 100).toFixed(2)}%).`,
            refs: [eirParams.effectiveRate.ref, eirParams.couponRate.ref],
          });
        }
      }
      // RT41-11: Do NOT `continue;` here — allow Path B to also inspect unconsumed rows below Path A!
    }

    // ── PATH B: Multi-Period Columnar SEC 10-K Debt Footnote (Principal − Unamortized Discount − DIC + Premium = Net CV + Rollforwards!) ──
    let headerRow = -1;
    let periods: Array<{ col: number; label: string }> = [];
    const scanHeaderLimit = consumedRows.size > 0 ? Math.min(maxRow, 150) : Math.min(maxRow, 30);
    for (let r = 1; r <= scanHeaderLimit; r++) {
      if (consumedRows.has(r)) continue;
      const rp: Array<{ col: number; label: string }> = [];
      for (let c = 2; c <= Math.min(maxCol, 30); c++) {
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
    if (periods.length === 0) continue;

    interface FootnoteCell {
      value: number;
      ref: DebtAmortCellRef;
      isTotalLabel: boolean;
      extraRefs?: DebtAmortCellRef[];
    }
    const seriesByCol = new Map<number, Map<FootnoteRowKey, FootnoteCell>>();
    const errByCol = new Map<number, Map<FootnoteRowKey, { err: string; label: string; ref: DebtAmortCellRef }>>();
    const matched = new Set<FootnoteRowKey>();

    for (let r = headerRow + 1; r <= Math.min(maxRow, 250); r++) {
      if (consumedRows.has(r)) continue;
      const lblCell = grid.get(`${r}:1`) ?? grid.get(`${r}:2`);
      const label = lblCell ? getStringFromCell(lblCell) : "";
      if (!label) continue;
      const key = classifyFootnoteRowLabel(label);
      if (!key) continue;
      const isTotLbl = /\btotal\b/i.test(label);
      const rSc = detectUnitScaleFromText(label);
      const effSc = rSc !== 1 ? rSc : sheetScale;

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
          ce.set(key, { err, label, ref: { sheet: sheet.name, address: cell.address, label } });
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
        const prev = cm.get(key);
        if (!prev) {
          cm.set(key, { value: n * effSc, ref: { sheet: sheet.name, address: cell.address, label }, isTotalLabel: isTotLbl });
          matched.add(key);
        } else if (isTotLbl && !prev.isTotalLabel) {
          // RT41-12: Prefer explicit "Total Principal" / "Total Net Carrying Value" over individual tranche rows!
          cm.set(key, { value: n * effSc, ref: { sheet: sheet.name, address: cell.address, label }, isTotalLabel: true });
        } else if (ADDITIVE_FN_KEYS.has(key) || (!prev.isTotalLabel && !isTotLbl && (key === "PRINCIPAL" || key === "UNAMORT_DISC" || key === "UNAMORT_DIC" || key === "UNAMORT_PREM"))) {
          // Sum multi-tranche lines cleanly when no explicit Total row has replaced them!
          prev.value += n * effSc;
          prev.extraRefs = [...(prev.extraRefs ?? []), { sheet: sheet.name, address: cell.address, label }];
        }
      }
    }

    // RT41-07: Require BOTH verifiable carrying-value pair (`PRINCIPAL && NET_CV`) OR rollforward pair (`BEG_CV && NET_CV`) + unamortized anchor so generic Balance Sheets NEVER hijack multi-tab workbooks!
    const hasUnamortAnchor = matched.has("UNAMORT_DISC") || matched.has("UNAMORT_DIC") || matched.has("UNAMORT_PREM");
    const hasVerifiableFootnote =
      (hasUnamortAnchor && matched.has("PRINCIPAL") && matched.has("NET_CV")) ||
      (matched.has("BEG_CV") && matched.has("NET_CV") && (matched.has("DISC_AMORT") || matched.has("DIC_AMORT") || matched.has("PREM_AMORT") || matched.has("TOTAL_AMORT"))) ||
      errByCol.size > 0;
    if (!hasVerifiableFootnote) continue;

    hasFootnoteSchedule = true;
    anySheetMatched = true;
    if (primaryCurrency === null) primaryCurrency = sheetCurrency;
    seenCurrencies.add(sheetCurrency);
    if (primaryStandard === "ASC 835-30 / IFRS 9" && sheetStd !== "ASC 835-30 / IFRS 9") {
      primaryStandard = sheetStd;
    }

    // RT41-07 + RT41-08: Sort Path B columns chronologically (fixes reverse-chronological 10-K `FY 2025 | FY 2024`!)
    const orderedPeriods = [...periods].sort((a, b) => {
      const pa = parsePureTemporalPeriod(a.label);
      const pb = parsePureTemporalPeriod(b.label);
      if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
      return a.col - b.col;
    });

    let prevFnNetCv: { value: number; ref: DebtAmortCellRef; period: string; parsed?: ReturnType<typeof parsePureTemporalPeriod> } | undefined;

    for (const pInfo of orderedPeriods) {
      const m = seriesByCol.get(pInfo.col) ?? new Map<FootnoteRowKey, FootnoteCell>();
      const errs = errByCol.get(pInfo.col) ?? new Map<FootnoteRowKey, { err: string; label: string; ref: DebtAmortCellRef }>();
      if (m.size === 0 && errs.size === 0) continue;

      for (const [, eInfo] of errs.entries()) {
        pushCheck({
          kind: "EIR_EVAL_ERROR",
          accountKey: "EIR_FOOTNOTE",
          sheet: sheet.name,
          period: pInfo.label,
          title: `Formula Error on ${eInfo.label} (${pInfo.label})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "Finite numeric value",
          formattedActual: eInfo.err,
          detail: `Cell ${sheet.name}!${eInfo.ref.address} ("${eInfo.label}") evaluated to Excel error ${eInfo.err}.`,
          refs: [eInfo.ref],
        });
      }

      const prin = m.get("PRINCIPAL");
      const uDisc = m.get("UNAMORT_DISC");
      const uDic = m.get("UNAMORT_DIC");
      const uPrem = m.get("UNAMORT_PREM");
      const netCv = m.get("NET_CV");
      const begCv = m.get("BEG_CV");
      const cashCoup = m.get("CASH_COUPON");
      const effInt = m.get("EFF_INT");
      const dAmort = m.get("DISC_AMORT");
      const dicAmort = m.get("DIC_AMORT");
      const pAmort = m.get("PREM_AMORT");
      const tAmort = m.get("TOTAL_AMORT");
      const pRepay = m.get("PRINCIPAL_REPAY");

      const snapRefs: DebtAmortCellRef[] = [];
      for (const v of m.values()) snapRefs.push(v.ref, ...(v.extraRefs ?? []));

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        period: pInfo.label,
        periodIndex: schedule.length,
        principalFace: prin?.value,
        begCarryingValue: begCv?.value,
        cashCoupon: cashCoup?.value,
        effectiveInterest: effInt?.value,
        discountAmort: dAmort?.value,
        dicAmort: dicAmort?.value,
        premiumAmort: pAmort?.value,
        totalAmort: tAmort?.value,
        principalRepayment: pRepay?.value,
        endUnamortDiscount: uDisc?.value,
        endUnamortDic: uDic?.value,
        endUnamortPremium: uPrem?.value,
        endCarryingValue: netCv?.value,
        refs: snapRefs,
      });

      // Footnote Check 1: Principal - Unamortized Discount - Unamortized DIC + Premium === Net Carrying Value
      if (
        !errs.has("PRINCIPAL") &&
        !errs.has("UNAMORT_DISC") &&
        !errs.has("UNAMORT_DIC") &&
        !errs.has("UNAMORT_PREM") &&
        !errs.has("NET_CV") &&
        prin &&
        netCv &&
        (uDisc || uDic || uPrem)
      ) {
        const expCv =
          prin.value -
          Math.abs(uDisc?.value ?? 0) -
          Math.abs(uDic?.value ?? 0) +
          Math.abs(uPrem?.value ?? 0);
        const diff = Math.abs(netCv.value - expCv);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EIR_CARRYING_VALUE_PROOF",
          accountKey: `EIR_FN_CV_${pInfo.label}`,
          sheet: sheet.name,
          period: pInfo.label,
          title: ok
            ? `ASC 835-30 Footnote Net Carrying Value Proof (${pInfo.label})`
            : `ASC 835-30 Footnote Net Carrying Value Break (${pInfo.label})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expCv,
          actualValue: netCv.value,
          formattedExpected: fmtCurrency(expCv, sheetCurrency),
          formattedActual: fmtCurrency(netCv.value, sheetCurrency),
          detail: ok
            ? `Principal (${fmtCurrency(prin.value, sheetCurrency)}) net of unamortized discount/DIC/premium ties to Net Carrying Value (${fmtCurrency(netCv.value, sheetCurrency)}).`
            : `Expected Net Carrying Value ${fmtCurrency(expCv, sheetCurrency)}, but footnote reports ${fmtCurrency(netCv.value, sheetCurrency)} (variance ${fmtCurrency(diff, sheetCurrency)}).`,
          refs: [prin.ref, uDisc?.ref, uDic?.ref, uPrem?.ref, netCv.ref].filter((x): x is DebtAmortCellRef => Boolean(x)),
        });
      }

      // RT41-08: Footnote Check 2: Amortization Bridge when Eff Int + Cash Coupon + Amort exist in Path B!
      if (
        !errs.has("EFF_INT") &&
        !errs.has("CASH_COUPON") &&
        !errs.has("DISC_AMORT") &&
        !errs.has("DIC_AMORT") &&
        !errs.has("PREM_AMORT") &&
        !errs.has("TOTAL_AMORT") &&
        effInt &&
        cashCoup &&
        (tAmort || dAmort || dicAmort || pAmort)
      ) {
        const expNet = Math.abs(effInt.value) - Math.abs(cashCoup.value);
        const actNet = tAmort
          ? tAmort.value
          : Math.abs(dAmort?.value ?? 0) + Math.abs(dicAmort?.value ?? 0) - Math.abs(pAmort?.value ?? 0);
        const diff = Math.abs(actNet - expNet);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EIR_AMORTIZATION_BRIDGE",
          accountKey: `EIR_FN_AMORT_${pInfo.label}`,
          sheet: sheet.name,
          period: pInfo.label,
          title: ok ? `Footnote Amortization Bridge (${pInfo.label})` : `Footnote Amortization Bridge Break (${pInfo.label})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expNet,
          actualValue: actNet,
          formattedExpected: fmtCurrency(expNet, sheetCurrency),
          formattedActual: fmtCurrency(actNet, sheetCurrency),
          detail: ok
            ? `Effective Interest − Cash Coupon (${fmtCurrency(expNet, sheetCurrency)}) ties to footnote amortization (${fmtCurrency(actNet, sheetCurrency)}).`
            : `Expected footnote amortization ${fmtCurrency(expNet, sheetCurrency)}, but footnote reports ${fmtCurrency(actNet, sheetCurrency)}.`,
          refs: [effInt.ref, cashCoup.ref, tAmort?.ref, dAmort?.ref, dicAmort?.ref, pAmort?.ref].filter((x): x is DebtAmortCellRef => Boolean(x)),
        });
      }

      // RT41-08: Footnote Check 3: Carrying Value Rollforward (`Beg CV + Net Amort - Principal Repaid === End Net CV`)
      if (
        !errs.has("BEG_CV") &&
        !errs.has("NET_CV") &&
        !errs.has("DISC_AMORT") &&
        !errs.has("DIC_AMORT") &&
        !errs.has("PREM_AMORT") &&
        !errs.has("TOTAL_AMORT") &&
        !errs.has("PRINCIPAL_REPAY") &&
        begCv &&
        netCv &&
        (tAmort || dAmort || dicAmort || pAmort || pRepay)
      ) {
        const netDelta = tAmort
          ? tAmort.value
          : Math.abs(dAmort?.value ?? 0) + Math.abs(dicAmort?.value ?? 0) - Math.abs(pAmort?.value ?? 0);
        const expEnd = begCv.value + netDelta - Math.abs(pRepay?.value ?? 0);
        const diff = Math.abs(netCv.value - expEnd);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EIR_ROLLFORWARD_PROOF",
          accountKey: `EIR_FN_RF_${pInfo.label}`,
          sheet: sheet.name,
          period: pInfo.label,
          title: ok ? `Carrying Value Rollforward (${pInfo.label})` : `Carrying Value Rollforward Break (${pInfo.label})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEnd,
          actualValue: netCv.value,
          formattedExpected: fmtCurrency(expEnd, sheetCurrency),
          formattedActual: fmtCurrency(netCv.value, sheetCurrency),
          detail: ok
            ? `Beg Carrying Value (${fmtCurrency(begCv.value, sheetCurrency)}) + Activity ties to Ending Carrying Value (${fmtCurrency(netCv.value, sheetCurrency)}).`
            : `Expected Ending Carrying Value ${fmtCurrency(expEnd, sheetCurrency)}, but footnote reports ${fmtCurrency(netCv.value, sheetCurrency)}.`,
          refs: [begCv.ref, tAmort?.ref, dAmort?.ref, dicAmort?.ref, pAmort?.ref, pRepay?.ref, netCv.ref].filter((x): x is DebtAmortCellRef => Boolean(x)),
        });
      }

      // RT41-08: Footnote Check 4: Chronological Opening Carryforward
      const parsedCur = parsePureTemporalPeriod(pInfo.label);
      if (
        prevFnNetCv &&
        begCv &&
        !errs.has("BEG_CV") &&
        prevFnNetCv.parsed &&
        parsedCur &&
        prevFnNetCv.parsed.granularity === parsedCur.granularity &&
        parsedCur.seq === prevFnNetCv.parsed.seq + 1
      ) {
        const diff = Math.abs(begCv.value - prevFnNetCv.value);
        const ok = diff <= moneyTol;
        pushCheck({
          kind: "EIR_ROLLFORWARD_PROOF",
          accountKey: `EIR_FN_CARRY_${pInfo.label}`,
          sheet: sheet.name,
          period: pInfo.label,
          title: ok
            ? `Carrying Value Opening Carryforward (${prevFnNetCv.period} -> ${pInfo.label})`
            : `Carrying Value Opening Carryforward Break (${prevFnNetCv.period} -> ${pInfo.label})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: prevFnNetCv.value,
          actualValue: begCv.value,
          formattedExpected: fmtCurrency(prevFnNetCv.value, sheetCurrency),
          formattedActual: fmtCurrency(begCv.value, sheetCurrency),
          detail: ok
            ? `Prior Ending Carrying Value (${fmtCurrency(prevFnNetCv.value, sheetCurrency)}) carries cleanly into ${pInfo.label}.`
            : `Prior Ending Carrying Value (${fmtCurrency(prevFnNetCv.value, sheetCurrency)}) does not match Beginning Carrying Value (${fmtCurrency(begCv.value, sheetCurrency)}).`,
          refs: [prevFnNetCv.ref, begCv.ref],
        });
      }

      if (netCv) prevFnNetCv = { value: netCv.value, ref: netCv.ref, period: pInfo.label, parsed: parsedCur };
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(
      `Multiple currencies detected across ASC 835-30 / IFRS 9 debt amortization schedules (${Array.from(seenCurrencies).join(", ")}); each sheet was audited in its native reporting currency.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: DebtAmortAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT41-07: Sort chronologically when picking latest metrics so reverse-chronological 10-K columns always pick the newest period!
  const sortedSched = [...schedule].sort((a, b) => {
    const pa = parsePureTemporalPeriod(a.period);
    const pb = parsePureTemporalPeriod(b.period);
    if (pa && pb && pa.granularity === pb.granularity) return pa.seq - pb.seq;
    return a.periodIndex - b.periodIndex;
  });
  const latestRow = sortedSched.length > 0 ? sortedSched[sortedSched.length - 1] : undefined;
  const latestUnamort =
    latestRow &&
    (latestRow.endUnamortDiscount !== undefined ||
      latestRow.endUnamortDic !== undefined ||
      latestRow.endUnamortPremium !== undefined)
      ? Math.abs(latestRow.endUnamortDiscount ?? 0) +
        Math.abs(latestRow.endUnamortDic ?? 0) -
        Math.abs(latestRow.endUnamortPremium ?? 0)
      : undefined;

  return {
    sourceName,
    evaluatedAtIso,
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel: primaryStandard,
      hasEirTable,
      hasFootnoteSchedule,
      periodCount: schedule.length,
      periodsPerYear: latestPeriodsPerYear,
      statedCouponRate: latestCouponRate,
      effectiveInterestRate: latestEirRate,
      latestPrincipalFace: latestRow?.principalFace,
      latestPrincipalFaceCurrency: latestRow?.currency ?? primaryCurrency ?? wbCurrency,
      latestNetCarryingValue: latestRow?.endCarryingValue,
      latestNetCarryingValueCurrency: latestRow?.currency ?? primaryCurrency ?? wbCurrency,
      latestUnamortizedNet: latestUnamort,
      latestUnamortizedNetCurrency: latestRow?.currency ?? primaryCurrency ?? wbCurrency,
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

export function buildDebtAmortAuditMemoMarkdown(
  report: DebtAmortAuditReport,
  engagement?: EngagementMetadata,
): string {
  const ccy = report.currency;
  const lines: string[] = [
    "# Crossfoot ASC 835-30 / IFRS 9 Effective Interest Rate (EIR) & Debt Issuance Cost Audit Memo",
    "",
    `- **Client / Source:** ${mdCell(engagement?.clientName ?? report.sourceName)}`,
    `- **Standard:** ${mdCell(report.metrics.standardLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
    `- **Currency:** ${mdCell(ccy)} · **Periods Audited:** ${report.metrics.periodCount}`,
  ];
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (report.metrics.latestPrincipalFace !== undefined) {
    lines.push(
      `- **Principal Face Value:** ${fmtCurrency(report.metrics.latestPrincipalFace, report.metrics.latestPrincipalFaceCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.latestNetCarryingValue !== undefined) {
    lines.push(
      `- **Ending Net Carrying Value:** ${fmtCurrency(report.metrics.latestNetCarryingValue, report.metrics.latestNetCarryingValueCurrency ?? ccy)}`,
    );
  }
  if (report.metrics.statedCouponRate !== undefined && report.metrics.effectiveInterestRate !== undefined) {
    lines.push(
      `- **Stated Coupon vs Effective Interest Rate:** ${(report.metrics.statedCouponRate * 100).toFixed(3)}% vs ${(report.metrics.effectiveInterestRate * 100).toFixed(3)}%`,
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic ASC 835-30 / IFRS 9 EIR & debt carrying value verifier)._`,
  );
  return lines.join("\n");
}
