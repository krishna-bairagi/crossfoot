/**
 * Crossfoot v6.5.0 — Institutional Aviation, Shipping & Logistics Fleet Economics Audit Engine
 * (DOT Form 41 / IATA / US GAAP ASC 842 / IFRS 16 Airline & Transport Operating KPIs).
 *
 * Deterministic Proofs:
 *  1. Traffic, Capacity & Unit Revenue:
 *     - Load Factor = RPM / ASM (or metric RPK / ASK)
 *     - Passenger Yield = Passenger Revenue / RPM (auto-scales cents vs dollars; zero-decimal JPY/KRW aware!)
 *     - PRASM (PRASK) = Passenger Revenue / ASM (ASK) & Load Factor × Passenger Yield
 *     - RASM / TRASM (RASK) = Total Operating Revenue / ASM (ASK)
 *     - Operating Revenue Bridge = Passenger + Cargo + Other/Ancillary Revenue
 *  2. Unit Cost & Fuel Economics:
 *     - CASM (CASK) = Total Operating Expenses / ASM (ASK)
 *     - CASM-ex Fuel (CASK-ex Fuel) = (Total Operating Expenses − Aircraft Fuel) / ASM (ASK)
 *     - Unit Operating Spread = RASM − CASM
 *     - Aircraft Fuel Expense = Fuel Gallons (Liters) × Avg Fuel Price per Gallon (Liter)
 *  3. Operating Profitability, EBITDAR & Fleet Leverage:
 *     - Operating Income (EBIT) = Total Operating Revenue − Total Operating Expenses
 *     - EBITDA = Operating Income + D&A; EBITDAR = EBITDA + Aircraft Rent; EBITDAR Margin = EBITDAR / Revenue
 *     - Adjusted Debt = Total Debt + Aircraft Lease Liabilities (or 7×/8× Capitalized Aircraft Rent when explicitly labeled)
 *     - Adjusted Debt / Annualized EBITDAR Leverage (x) (periodicity-aligned for Q1/H1/9M/monthly schedules!)
 *     - Daily Aircraft Utilization = Block Hours / (Average Operating Aircraft × Exact Calendar Days in Period)
 *  4. 4 Independent Aviation / Transport Risk Watches (AMBER):
 *     - Unit Margin / Load Factor Watch (CASM > RASM or Load Factor < 75%)
 *     - Fuel Concentration Watch (Aircraft Fuel > 35% of Total Operating Expenses)
 *     - EBITDAR Leverage / Distress Watch (Adjusted Debt / EBITDAR > 5.0x or EBITDAR <= 0)
 *     - Fleet Utilization Watch (Daily Utilization < 7.0 hrs/day)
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

export interface AirlineCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export type AirlineCheckKind =
  | "AIR_UNIT_REVENUE_PROOF"
  | "AIR_UNIT_COST_FUEL_PROOF"
  | "AIR_EBITDAR_FLEET_PROOF"
  | "AIR_OPERATIONAL_WATCH"
  | "AIR_EVAL_ERROR";

export interface AirlineAuditCheck {
  id: string;
  kind: AirlineCheckKind;
  accountKey: string;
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
  refs: AirlineCellRef[];
}

export interface AirlinePeriodSchedule {
  sheet: string;
  currency: string;
  capacityUnit: "ASM" | "ASK";
  fuelUnit: "gal" | "L";
  period: string;
  periodIndex: number;
  daysInPeriod: number;
  periodsPerYear: number;
  moneyTol?: number;
  // Capacity & Traffic
  asm?: number; // Available Seat Miles / Kilometers (raw seats × miles/km)
  rpm?: number; // Revenue Passenger Miles / Kilometers
  loadFactor?: number; // fraction 0..1
  // Revenue & Unit Revenue (in currency subunit: cents for USD/EUR/GBP, whole yen for JPY/KRW)
  passengerRevenue?: number;
  cargoRevenue?: number;
  otherRevenue?: number;
  totalRevenue?: number;
  passengerYieldCents?: number;
  prasmCents?: number;
  rasmCents?: number;
  // Cost, Fuel & Unit Cost
  totalOpEx?: number;
  fuelExpense?: number;
  fuelGallons?: number; // gallons or liters
  avgFuelPrice?: number; // $/gal or $/L
  casmCents?: number;
  casmExFuelCents?: number;
  unitSpreadCents?: number; // RASM - CASM
  // Operating Profit, EBITDAR & Fleet Utilization
  operatingIncome?: number;
  da?: number;
  ebitda?: number;
  aircraftRent?: number;
  ebitdar?: number;
  ebitdarIsAnnualized?: boolean;
  ebitdarMargin?: number;
  totalDebt?: number;
  aircraftLeaseLiab?: number;
  adjustedDebt?: number;
  adjustedDebtToEbitdar?: number;
  avgAircraft?: number;
  blockHours?: number;
  dailyUtilizationHrs?: number;
  refs: AirlineCellRef[];
}

export interface AirlineMetrics {
  standardLabel: string;
  capacityUnit: "ASM" | "ASK";
  periodCount: number;
  hasUnitRev: boolean;
  hasUnitCostFuel: boolean;
  hasEbitdarFleet: boolean;
  latestLoadFactor?: number;
  latestRasmCents?: number;
  latestRasmCurrency?: string;
  latestRasmCapUnit?: "ASM" | "ASK";
  latestRasmSheet?: string;
  latestRasmPeriod?: string;
  latestPrasmCents?: number;
  latestCasmCents?: number;
  latestCasmCurrency?: string;
  latestCasmCapUnit?: "ASM" | "ASK";
  latestCasmSheet?: string;
  latestCasmPeriod?: string;
  latestCasmExFuelCents?: number;
  latestYieldCents?: number;
  latestUnitSpreadCents?: number;
  latestUnitSpreadCurrency?: string;
  latestEbitdar?: number;
  latestEbitdarCurrency?: string;
  latestEbitdarMargin?: number;
  latestAdjDebtToEbitdar?: number;
  latestUtilizationHrs?: number;
}

export interface AirlineAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  currency: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  metrics: AirlineMetrics;
  schedule: AirlinePeriodSchedule[];
  checks: AirlineAuditCheck[];
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface AirlineAuditOptions {
  materiality?: number;
  currency?: string;
}

type AirKey =
  | "ASM"
  | "RPM"
  | "LOAD_FACTOR"
  | "PASSENGER_REV"
  | "CARGO_REV"
  | "OTHER_REV"
  | "TOTAL_REV"
  | "YIELD"
  | "PRASM"
  | "RASM"
  | "TOTAL_OPEX"
  | "FUEL_EXPENSE"
  | "FUEL_GALLONS"
  | "AVG_FUEL_PRICE"
  | "CASM"
  | "CASM_EX_FUEL"
  | "UNIT_SPREAD"
  | "OPERATING_INCOME"
  | "DA"
  | "EBITDA"
  | "AIRCRAFT_RENT"
  | "EBITDAR"
  | "EBITDAR_MARGIN"
  | "TOTAL_DEBT"
  | "AIRCRAFT_LEASE_LIAB"
  | "ADJUSTED_DEBT"
  | "ADJ_DEBT_EBITDAR"
  | "AVG_AIRCRAFT"
  | "BLOCK_HOURS"
  | "DAILY_UTILIZATION";

const PCT_KEYS = new Set<AirKey>(["LOAD_FACTOR", "EBITDAR_MARGIN"]);
const CENTS_UNIT_KEYS = new Set<AirKey>(["YIELD", "PRASM", "RASM", "CASM", "CASM_EX_FUEL", "UNIT_SPREAD"]);
const RATIO_OR_RATE_KEYS = new Set<AirKey>(["AVG_FUEL_PRICE", "ADJ_DEBT_EBITDAR", "DAILY_UTILIZATION", "AVG_AIRCRAFT"]);
const VOL_CAPACITY_KEYS = new Set<AirKey>(["ASM", "RPM"]);
const FUEL_VOL_KEYS = new Set<AirKey>(["FUEL_GALLONS"]);
const HOURS_KEYS = new Set<AirKey>(["BLOCK_HOURS"]);
const EXCEL_ERROR_RE = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA|ERROR!)$/i;
const ZERO_DECIMAL_CCYS = new Set(["JPY", "KRW", "VND", "IDR"]);

function unitSubunitFactor(currency: string): number {
  return ZERO_DECIMAL_CCYS.has(currency.toUpperCase()) ? 1 : 100;
}

function detectCurrencyFromText(text: string): string | null {
  if (/\b(?:EUR|euros?|€)\b|€/i.test(text)) return "EUR";
  if (/\b(?:GBP|£)\b|£/i.test(text)) return "GBP";
  if (/\b(?:CNY|RMB)\b/i.test(text)) return "CNY";
  if (/\b(?:JPY|¥)\b|¥/i.test(text)) return "JPY";
  if (/\bKRW\b|₩/i.test(text)) return "KRW";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSGD\b|(?<![A-Z&])S\$/i.test(text)) return "SGD";
  if (/\bHKD\b|(?<![A-Z&])HK\$/i.test(text)) return "HKD";
  if (/\bINR\b|₹/i.test(text)) return "INR";
  if (/\bCAD\b|(?<![A-Z&])CA?\$|(?<![A-Z&])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Z&])A\$/i.test(text)) return "AUD";
  if (/\bAED\b/i.test(text)) return "AED";
  if (/\bUSD\b|(?<![A-Z&])US\$/i.test(text)) return "USD";
  if (/(?<![A-Z])\$/.test(text)) return "USD";
  return null;
}

function currencySymbol(code: string): string {
  switch (code.toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY":
    case "CNY": return "¥";
    case "KRW": return "₩";
    case "INR": return "₹";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "SGD": return "S$";
    case "HKD": return "HK$";
    case "CHF": return "CHF ";
    case "AED": return "AED ";
    default: return `${code.toUpperCase()} `;
  }
}

function fmtCurrency(v: number, currency: string): string {
  const sym = currencySymbol(currency);
  const abs = Math.abs(v);
  if (abs < 0.005) return `${sym}0.00`;
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

// RT55-02: Currency-aware unit-revenue / unit-cost formatting (JPY ¥18.50, GBP 18.50p, EUR 18.50c, USD 18.50¢)
function fmtUnitSubunit(v: number, currency: string): string {
  const ccy = currency.toUpperCase();
  if (ZERO_DECIMAL_CCYS.has(ccy)) {
    const sign = v < 0 ? "-" : "";
    return `${sign}${currencySymbol(ccy)}${Math.abs(v).toFixed(2)}`;
  }
  const suffix = ccy === "GBP" ? "p" : ccy === "EUR" ? "c" : ccy === "INR" ? " paise" : "¢";
  return `${v.toFixed(2)}${suffix}`;
}

function fmtRate(v: number, currency: string, unit: string): string {
  return `${currencySymbol(currency)}${v.toFixed(2)}/${unit}`;
}

function fmtMult(v: number): string {
  return `${v.toFixed(2)}x`;
}

function fmtHours(v: number): string {
  return `${v.toFixed(2)} hrs/day`;
}

// RT55-07: Strip plural & parenthesized volume tokens (ASMs, RPMs, ASKs, RPKs, litres, ASM (in billions)) before inferring money scale!
function inferMoneyScaleFromText(text: string): number {
  const cleaned = text
    .replace(
      /\b(?:asms?|rpms?|asks?|rpks?|gallons?|gal|lit(?:er|re)s?|hours?|aircraft|seats?|fuel|traffic|capacity)\b(?:\s*\/\s*(?:asms?|rpms?|asks?|rpks?|gallons?|gal|lit(?:er|re)s?))*\s*(?:\(\s*(?:in\s+)?(?:millions?|billions?|thousands?|mm|mn|bn|k|m|b)\s*\)|(?:in\s+)?(?:millions?|billions?|thousands?|mm|mn|bn|k)\b)/gi,
      " ",
    )
    .replace(
      /\b(?:in\s+)?(?:millions?|billions?|thousands?)\s+of\s+(?:asms?|rpms?|asks?|rpks?|gallons?|lit(?:er|re)s?|hours?|miles?|kilometers?)\b/gi,
      " ",
    )
    .replace(/\b(?:except\s+per\s+share|per\s+asm|per\s+ask|per\s+gallon|per\s+lit(?:er|re)|cents?|pence)\b/gi, " ");
  const CCY_TOK = `(?:USD|EUR|GBP|CHF|CAD|AUD|SGD|HKD|INR|AED|JPY|KRW|CNY|euros?)`;
  if (
    new RegExp(`(?:[\\$€£¥₹₩]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:billions?|bn\\b|[bB]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹₩])\\s*(?:billions?|bn|[bB])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e9;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹₩]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:millions?|mn\\b|mm\\b|[mM]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹₩])\\s*(?:millions?|mn|mm|[mM])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e6;
  }
  if (
    new RegExp(`(?:[\\$€£¥₹₩]|\\b${CCY_TOK}\\b)\\s*(?:in\\s+)?(?:thousands?|000s?\\b|[kK]\\b)|\\(\\s*(?:in\\s+)?(?:${CCY_TOK}\\s+|[\\$€£¥₹₩])\\s*(?:thousands?|000s?|[kK])\\s*\\)`, "i").test(
      cleaned,
    )
  ) {
    return 1e3;
  }
  if (/\b(?:in\s+)?billions?\b|\(\s*bn\s*\)/i.test(cleaned)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:mn|mm)\s*\)/i.test(cleaned)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?000s?\s*\)/i.test(cleaned)) return 1e3;
  return 1;
}

// RT55-07: Dedicated volume-scale parser supporting (in M), (M gal), (B mi), (in billions), (000s), and explicit unscaled (actual/exact/raw)!
function inferVolumeScaleFromText(text: string): number | null {
  if (/\(\s*(?:actual|exact|raw|unscaled|ones|units?)\s*\)|\b(?:actual|exact|unscaled)\s+(?:gallons?|lit(?:er|re)s?|hours?|asms?|rpms?|asks?|rpks?)\b/i.test(text)) {
    return 1;
  }
  if (/\b(?:billions?|bn)\b|\(\s*(?:in\s+)?b(?:\s+(?:mi|km|gal|l|asm|ask|rpm|rpk))?\s*\)/i.test(text)) return 1e9;
  if (/\b(?:millions?|mn|mm)\b|\(\s*(?:in\s+)?m(?:\s+(?:mi|km|gal|l|asm|ask|rpm|rpk))?\s*\)/i.test(text)) return 1e6;
  if (/\b(?:thousands?|000s?)\b|\(\s*(?:in\s+)?k(?:\s+(?:hrs?|hours?|gal|l))?\s*\)/i.test(text)) return 1e3;
  return null;
}

function colIdxToLetters(col0: number): string {
  let n = col0 + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

// RT55-01 & RT55-09: Parse unit-suffixed strings ("18.50 cents", "$0.185/ASM", "$2.85/gal") & keep Load Factor 1.05 as 105% (divide only > 1.5)!
function cellNumericValue(cell: XlsxCellModel | undefined, isPctField = false, isLoadFactor = false): number | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  const pctThresh = isLoadFactor ? 2.0 : 1.5;
  if (typeof v === "number" && Number.isFinite(v)) {
    if (isPctField && !cell.isPercentFmt && Math.abs(v) > pctThresh && Math.abs(v) <= 100) return v / 100;
    return v;
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || s === "-" || s === "—" || s === "–" || /^n\/a$/i.test(s) || EXCEL_ERROR_RE.test(s)) return null;
    const isParen = /^(?:(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|AED|US|CA)?\s*[$€£¥₹₩]?\s*)?\([^)]*\)\s*(?:[%¢pxc]|cents?|pence)?$/i.test(s);
    const isPct = s.endsWith("%") || /\(\s*[\d.,]+%\s*\)/.test(s) || /\(\s*[\d.,]+\s*\)\s*%$/.test(s);
    const cleaned = s
      .replace(/\s*\/\s*(?:asms?|asks?|rpms?|rpks?|gal(?:lon)?s?|lit(?:er|re)s?|l|day|aircraft)\b/gi, "")
      .replace(/\s*(?:cents?|pence|paise|hrs?(?:\/day)?|hours?\/day)\b/gi, "")
      .replace(/[(),$€£¥₹₩%¢\s,]/gi, "")
      .replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|SGD|HKD|JPY|KRW|CNY|INR|AED|US|CA)/i, "")
      .replace(/(?:x|p|c)$/i, "");
    if (!cleaned || !/^[+-]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(cleaned)) return null;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return null;
    const signed = isParen ? -Math.abs(n) : n;
    if (isPct) return signed / 100;
    if (isPctField && Math.abs(signed) > pctThresh && Math.abs(signed) <= 100) return signed / 100;
    return signed;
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

function normalizeLabel(s: string): string {
  return s
    .replace(/[\u2010-\u2015\u2212]/g, "-")
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

function stripOnlyUnitParens(s: string): string {
  return s
    .replace(
      /\(\s*(?:in\s+(?:thousands?|millions?|billions?)|note\s+\d+|usd|eur|gbp|cad|aud|chf|sgd|hkd|inr|aed|jpy|krw|\$[kmb]|000s?|%|bps|mm|mn|bn|x|hrs?\/day)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();
}

// RT55-10: Do NOT match standalone EBITDAR or generic Load Factor as aviation banner context!
function isAirlineContext(text: string): boolean {
  return /\b(?:airline|aviation|carrier|dot\s+form\s*41|\biata\b|\brasm\b|\btrasm\b|\bprasm\b|\bcasm\b|\brask\b|\bprask\b|\bcask\b|available\s+seat\s+(?:miles?|kilometers?)|revenue\s+passenger\s+(?:miles?|kilometers?)|passenger\s+load\s+factor|aircraft\s+(?:fuel|rent|utilization|fleet)|block\s+hours)\b/i.test(
    text,
  );
}

function isIataMetricContext(text: string): boolean {
  return /\b(?:\basks?\b|\brpks?\b|\brask\b|\bprask\b|\bcask\b|seat\s+kilometers?|passenger\s+kilometers?|lit(?:er|re)s?|ifrs\s*16|\biata\b)\b/i.test(text);
}

function isUsAirlineContext(text: string): boolean {
  return /\b(?:dot\s+form\s*41|\basms?\b|\brpms?\b|\brasm\b|\bprasm\b|\bcasm\b|seat\s+miles?|passenger\s+miles?|gallons?|asc\s*842|us\s*gaap|u\.s\.\s*gaap)\b/i.test(text);
}

// RT55-04: Exact calendar-day helpers for leap years, quarters, halves, months & YTD windows!
function isLeapYear(yr: number): boolean {
  return (yr % 4 === 0 && yr % 100 !== 0) || yr % 400 === 0;
}
function daysInYear(yr: number): number {
  return isLeapYear(yr) ? 366 : 365;
}
function daysInMonth(yr: number, mo: number): number {
  return new Date(Date.UTC(yr, mo, 0)).getUTCDate();
}
function daysBetweenMonthsInclusive(yr: number, startMo: number, endMo: number): number {
  let total = 0;
  for (let m = startMo; m <= endMo; m++) total += daysInMonth(yr, m);
  return total;
}
function daysInQuarter(yr: number, q: number): number {
  const start = (q - 1) * 3 + 1;
  return daysBetweenMonthsInclusive(yr, start, start + 2);
}
function daysInHalf(yr: number, h: number): number {
  return h === 1 ? daysBetweenMonthsInclusive(yr, 1, 6) : daysBetweenMonthsInclusive(yr, 7, 12);
}
function daysEndingAtDate(yr: number, endMo: number, endDay: number, monthsCount: number): number {
  const endUtc = Date.UTC(yr, endMo - 1, endDay);
  const startDate = new Date(Date.UTC(yr, endMo - 1 - monthsCount, endDay));
  const diffDays = Math.round((endUtc - startDate.getTime()) / 86400000);
  return diffDays > 0 ? diffDays : Math.round((daysInYear(yr) * monthsCount) / 12);
}

interface ParsedAirPeriod {
  granularity: string;
  seq: number;
  endSortKey: number;
  daysInPeriod: number;
  periodsPerYear: number;
}

function parseAirPeriodOrder(label: string): ParsedAirPeriod | null {
  const stripped = label.trim().replace(/\s*\(\s*(?:est\.?|e|p|a|act\.?|actual|audited|unaudited)\s*\)\s*$/i, "").trim();
  const ytdQ = /^(?:ytd\s+q([1-3])\s+((?:19|20)\d{2})|q([1-3])\s+((?:19|20)\d{2})\s+ytd)$/i.exec(stripped);
  if (ytdQ) {
    const q = Number(ytdQ[1] ?? ytdQ[3]);
    const yr = Number(ytdQ[2] ?? ytdQ[4]);
    const md = q === 1 ? 331 : q === 2 ? 630 : 930;
    const days = daysBetweenMonthsInclusive(yr, 1, q * 3);
    return { granularity: `YTD_Q${q}`, seq: yr, endSortKey: yr * 10000 + md, daysInPeriod: days, periodsPerYear: 4 / q };
  }
  const nMon = /^(3|6|9|12)m\s*(?:fy\s*)?((?:19|20)\d{2})$/i.exec(stripped);
  if (nMon) {
    const mCnt = Number(nMon[1]);
    const yr = Number(nMon[2]);
    const md = mCnt === 3 ? 331 : mCnt === 6 ? 630 : mCnt === 9 ? 930 : 1231;
    const days = daysBetweenMonthsInclusive(yr, 1, mCnt);
    return { granularity: `M${mCnt}`, seq: yr, endSortKey: yr * 10000 + md, daysInPeriod: days, periodsPerYear: 12 / mCnt };
  }
  const hNum = /^([12])h\s*(?:fy\s*)?((?:19|20)\d{2})$/i.exec(stripped);
  if (hNum) {
    const h = Number(hNum[1]);
    const yr = Number(hNum[2]);
    return {
      granularity: "HALF",
      seq: yr * 2 + (h - 1),
      endSortKey: yr * 10000 + (h === 1 ? 630 : 1231),
      daysInPeriod: daysInHalf(yr, h),
      periodsPerYear: 2,
    };
  }
  const monMap: Record<string, number> = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  };
  const monYr = /^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+((?:19|20)\d{2})$/i.exec(stripped);
  if (monYr) {
    const mo = monMap[monYr[1]!.slice(0, 3).toLowerCase()] ?? 1;
    const yr = Number(monYr[2]);
    const d = daysInMonth(yr, mo);
    return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + d, daysInPeriod: d, periodsPerYear: 12 };
  }
  const pure = parsePureTemporalPeriod(stripped);
  if (pure) {
    if (pure.granularity === "YEAR") {
      return { granularity: "YEAR", seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, daysInPeriod: daysInYear(pure.seq), periodsPerYear: 1 };
    }
    if (pure.granularity === "HALF") {
      const yr = Math.floor(pure.seq / 2);
      const h = (pure.seq % 2) + 1;
      return { granularity: "HALF", seq: pure.seq, endSortKey: yr * 10000 + (h === 1 ? 630 : 1231), daysInPeriod: daysInHalf(yr, h), periodsPerYear: 2 };
    }
    if (pure.granularity === "QUARTER") {
      const yr = Math.floor(pure.seq / 4);
      const q = (pure.seq % 4) + 1;
      const md = q === 1 ? 331 : q === 2 ? 630 : q === 3 ? 930 : 1231;
      return { granularity: "QUARTER", seq: pure.seq, endSortKey: yr * 10000 + md, daysInPeriod: daysInQuarter(yr, q), periodsPerYear: 4 };
    }
    return { granularity: pure.granularity, seq: pure.seq, endSortKey: pure.seq * 10000 + 1231, daysInPeriod: daysInYear(pure.seq), periodsPerYear: 1 };
  }
  const ym = /^((?:19|20)\d{2})-(\d{2})$/.exec(stripped);
  if (ym) {
    const yr = Number(ym[1]), mo = Number(ym[2]);
    if (mo >= 1 && mo <= 12) {
      const d = daysInMonth(yr, mo);
      return { granularity: "MONTH", seq: yr * 12 + (mo - 1), endSortKey: yr * 10000 + mo * 100 + d, daysInPeriod: d, periodsPerYear: 12 };
    }
  }
  const explicitPrefix = /^(three\s+months?\s+ended|six\s+months?\s+ended|nine\s+months?\s+ended|month\s+ended|year\s+ended|twelve\s+months?\s+ended|fiscal\s+year\s+ended)\s+/i.exec(stripped);
  const explicitMonths = explicitPrefix
    ? /three/i.test(explicitPrefix[1]!)
      ? 3
      : /six/i.test(explicitPrefix[1]!)
        ? 6
        : /nine/i.test(explicitPrefix[1]!)
          ? 9
          : /month\s+ended/i.test(explicitPrefix[1]!) && !/months/i.test(explicitPrefix[1]!)
            ? 1
            : 12
    : 12;
  const datePart = explicitPrefix ? stripped.slice(explicitPrefix[0].length).trim() : stripped.replace(/^(?:as\s+of|as\s+at)\s+/i, "").trim();

  const buildDate = (yr: number, mo: number, day: number): ParsedAirPeriod => {
    const days = explicitMonths === 1 ? daysInMonth(yr, mo) : daysEndingAtDate(yr, mo, day, explicitMonths);
    return {
      granularity: explicitMonths === 3 ? "QUARTER" : explicitMonths === 6 ? "HALF" : explicitMonths === 9 ? "M9" : explicitMonths === 1 ? "MONTH" : "YEAR",
      seq: yr,
      endSortKey: yr * 10000 + mo * 100 + day,
      daysInPeriod: days,
      periodsPerYear: 12 / explicitMonths,
    };
  };
  const iso = /^((?:19|20)\d{2})-(\d{2})-(\d{2})$/.exec(datePart);
  if (iso) return buildDate(Number(iso[1]), Number(iso[2]), Number(iso[3]));
  const m = /^(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+(\d{1,2}),?\s+((?:19|20)\d{2})$/i.exec(
    datePart,
  );
  if (m) {
    const mo = monMap[m[1]!.slice(0, 3).toLowerCase()] ?? 12;
    return buildDate(Number(m[3]), mo, Number(m[2]));
  }
  return null;
}

const AIR_BENCHMARK_RE = /\b(?:target|guidance|budget|minimum|covenant\s+max|ceiling|threshold|forecast\s+range|midpoint|prior\s+year\s+change|yoy|%\s*change|variance)\b/i;
const SUB_SEGMENT_RE = /\b(?:mainline|regional|domestic|international|atlantic|pacific|latin|transatlantic)\b/i;
const NON_GAAP_CASM_QUAL_RE = /\b(?:special\s+items?|profit\s+sharing|refinery|third[\s-]*party|ex[\s-]*special)\b/i;

function classifyAirlineRow(rawLabel: string): {
  key: AirKey;
  isPrimary: boolean;
  isDollarsUnit?: boolean;
  isMetricCap?: boolean;
  isLiterFuel?: boolean;
  isNetLeverage?: boolean;
  capRentMultiple?: number;
} | null {
  const l = normalizeLabel(rawLabel);
  if (!l || l.length > 180) return null;
  if (/^(?:note|memo)\b/i.test(l)) return null;
  const lClean = stripOnlyUnitParens(l);
  const lNoParen = lClean.replace(/[()]/g, " ").replace(/\s+/g, " ").trim();
  if (AIR_BENCHMARK_RE.test(lNoParen)) return null;

  const isPrimaryTotal = /\b(?:total|consolidated)\b/i.test(lNoParen);
  const isSubSegment = SUB_SEGMENT_RE.test(lNoParen);
  const isMetricCap = /\b(?:asks?|rpks?|rask|prask|cask|kilometers?)\b/i.test(lNoParen);
  // RT55-01 & RT55-02: Explicit currency-unit check (NEVER fooled by 'c' in CASM/CASK/Cost!)
  const hasExplicitCentsInLabel = /¢|\b(?:cents?|pence|paise)\b|\(\s*[cp]\s*\)/i.test(l);
  const isDollarsUnit =
    /(?:[$€£¥₹₩]\s*\/|\b(?:usd|eur|gbp|cad|aud|chf|cny|jpy|krw|inr|dollars?|euros?|pounds?)\s*(?:per|\/)\s*(?:asm|ask|rpm|rpk)|\(\s*(?:usd|eur|gbp|cad|aud|chf|cny|jpy|in\s+usd|in\s+eur|in\s+gbp|\$|€|£|¥)\s*\))/i.test(
      l,
    ) && !hasExplicitCentsInLabel;
  const isLiterFuel = /\b(?:lit(?:er|re)s?|\/l\b)\b/i.test(lNoParen);

  // 1. Unit Economics, Ratios, Yields & Multiples FIRST
  if (/\b(?:passenger\s+)?load\s+factor\b/i.test(lNoParen)) {
    return { key: "LOAD_FACTOR", isPrimary: !isSubSegment };
  }
  // Check UNIT_SPREAD before CASM/RASM so "Unit Operating Spread (RASM - CASM)" never collides with CASM/RASM!
  if (/\b(?:unit\s+(?:operating\s+)?(?:spread|margin)|(?:t?rasm|rask)\s*-\s*(?:casm|cask))\b/i.test(lNoParen)) {
    return { key: "UNIT_SPREAD", isPrimary: !isSubSegment, isDollarsUnit, isMetricCap };
  }
  // RT55-08: Reject CASM-ex Special Items / Profit Sharing / Refinery from pure CASM-ex Fuel proof!
  if (
    /\b(?:casm[\s-]*ex(?:\s*[-–]?\s*fuel)?|cask[\s-]*ex(?:\s*[-–]?\s*fuel)?|cost\s+per\s+(?:asm|ask)\s+(?:ex(?:cluding)?\.?\s*fuel)|operating\s+cost\s+per\s+(?:asm|ask)\s+excluding\s+fuel)\b/i.test(
      lNoParen,
    ) &&
    !NON_GAAP_CASM_QUAL_RE.test(lNoParen) &&
    !/^\s*adjusted\s+(?:casm|cask)[\s-]*ex\b/i.test(lNoParen)
  ) {
    return { key: "CASM_EX_FUEL", isPrimary: !isSubSegment, isDollarsUnit, isMetricCap };
  }
  if (
    /\b(?:casm|cask|operating\s+cost\s+per\s+(?:available\s+seat\s+(?:mile|kilometer)|asm|ask)|cost\s+per\s+(?:available\s+seat\s+(?:mile|kilometer)|asm|ask))\b/i.test(
      lNoParen,
    ) &&
    !/\bex(?:cluding)?[\s-]*fuel\b/i.test(lNoParen) &&
    !NON_GAAP_CASM_QUAL_RE.test(lNoParen)
  ) {
    return { key: "CASM", isPrimary: !isSubSegment, isDollarsUnit, isMetricCap };
  }
  if (/\b(?:prasm|prask|passenger\s+revenue\s+per\s+(?:available\s+seat\s+(?:mile|kilometer)|asm|ask)|passenger\s+unit\s+revenue)\b/i.test(lNoParen)) {
    return { key: "PRASM", isPrimary: !isSubSegment, isDollarsUnit, isMetricCap };
  }
  if (/\b(?:t?rasm|rask|total\s+(?:operating\s+)?revenue\s+per\s+(?:available\s+seat\s+(?:mile|kilometer)|asm|ask)|revenue\s+per\s+(?:available\s+seat\s+(?:mile|kilometer)|asm|ask)|total\s+unit\s+revenue)\b/i.test(lNoParen)) {
    return { key: "RASM", isPrimary: !isSubSegment, isDollarsUnit, isMetricCap };
  }
  if (/\b(?:passenger\s+yield|yield\s+per\s+(?:rpm|rpk)|average\s+yield)\b/i.test(lNoParen)) {
    return { key: "YIELD", isPrimary: !isSubSegment, isDollarsUnit, isMetricCap };
  }
  if (/\b(?:(?:average\s+)?(?:aircraft\s+)?fuel\s+price(?:\s+per\s+(?:gallon|lit(?:er|re)))?|fuel\s+cost\s+per\s+(?:gallon|lit(?:er|re))|price\s+per\s+(?:gallon|lit(?:er|re)))\b/i.test(lNoParen)) {
    return { key: "AVG_FUEL_PRICE", isPrimary: true, isLiterFuel };
  }
  if (/\b(?:ebitdar\s+margin)\b/i.test(lNoParen)) return { key: "EBITDAR_MARGIN", isPrimary: true };
  // RT55-08: Distinguish Adjusted Net Debt / EBITDAR from gross Adjusted Debt / EBITDAR!
  if (/\b(?:adjusted\s+(?:total\s+)?debt\s*(?:\/|to)\s*ebitdar|lease[\s-]*adjusted\s+leverage|total\s+debt\s*(?:\/|to)\s*ebitdar|debt\s*(?:\/|to)\s*ebitdar)\b/i.test(lNoParen) && !/\bnet\s+debt\b/i.test(lNoParen)) {
    return { key: "ADJ_DEBT_EBITDAR", isPrimary: true };
  }
  if (/\b(?:(?:daily\s+)?(?:aircraft|fleet)\s+utilization|block\s+hours\s+per\s+(?:aircraft|day))\b/i.test(lNoParen)) {
    return { key: "DAILY_UTILIZATION", isPrimary: true };
  }

  if (/%|\b(?:ratio|margin|pct|percent|multiple|rate|yield|bps|per\s+share|eps|per\s+asm|per\s+ask)\b/i.test(lNoParen)) return null;

  // 2. Capacity, Traffic & Fleet Operations (RT55-08: deprioritize Mainline/Regional vs Consolidated!)
  if (/\b(?:available\s+seat\s+(?:miles?|kilometers?)|\basms?\b|\basks?\b)\b/i.test(lNoParen)) {
    return { key: "ASM", isPrimary: isPrimaryTotal || !isSubSegment, isMetricCap };
  }
  if (/\b(?:revenue\s+passenger\s+(?:miles?|kilometers?)|\brpms?\b|\brpks?\b)\b/i.test(lNoParen)) {
    return { key: "RPM", isPrimary: isPrimaryTotal || !isSubSegment, isMetricCap };
  }
  // RT55-08: Include "fuel burn" in FUEL_GALLONS!
  if (/\b(?:(?:aircraft\s+)?fuel\s+(?:gallons?|lit(?:er|re)s?|consumed|consumption|volume|burn)|gallons?\s+(?:of\s+fuel\s+)?consumed)\b/i.test(lNoParen)) {
    return { key: "FUEL_GALLONS", isPrimary: true, isLiterFuel };
  }
  if (/\b(?:(?:total\s+)?block\s+hours|flight\s+block\s+hours)\b/i.test(lNoParen)) return { key: "BLOCK_HOURS", isPrimary: true };
  // RT55-08: Exclude Ending / Year-End / Parked / Stored / On Order fleet snapshots from Average Operating Aircraft!
  if (
    /\b(?:average\s+(?:operating\s+)?(?:aircraft|fleet)(?:\s+count)?|operating\s+aircraft|active\s+aircraft)\b/i.test(lNoParen) &&
    !/\b(?:ending|year[\s-]*end|period[\s-]*end|on\s+order|ordered|parked|stored|retired|deliveries)\b/i.test(lNoParen)
  ) {
    return { key: "AVG_AIRCRAFT", isPrimary: /\baverage\b/i.test(lNoParen) };
  }

  // 3. Airline P&L, Fuel, Rent, EBITDAR & Leverage (RT55-08)
  // Check OTHER_REV before PASSENGER_REV so "Other Passenger Revenue" / "Ancillary/Loyalty Passenger Revenue" doesn't steal PASSENGER_REV!
  if (/\b(?:(?:other|ancillary|loyalty)(?:\s+(?:and|&)\s+(?:other|ancillary|loyalty))?(?:\s+passenger)?\s+revenues?)\b/i.test(lNoParen)) {
    return { key: "OTHER_REV", isPrimary: isPrimaryTotal };
  }
  if (/\b(?:(?:total\s+)?passenger\s+revenues?)\b/i.test(lNoParen) && !isSubSegment && !/\bcargo\b/i.test(lNoParen)) {
    return { key: "PASSENGER_REV", isPrimary: isPrimaryTotal };
  }
  if (/\b(?:(?:total\s+)?cargo\s+revenues?)\b/i.test(lNoParen)) return { key: "CARGO_REV", isPrimary: isPrimaryTotal };
  if (/\b(?:total\s+operating\s+revenues?|total\s+revenues?)\b/i.test(lNoParen) && !isSubSegment) return { key: "TOTAL_REV", isPrimary: isPrimaryTotal };
  // RT55-08: Support "Fuel Costs" / "Fuel and Oil" while excluding hedge/derivative/settlement/burn/per-ASM!
  if (
    /\b(?:(?:total\s+)?aircraft\s+fuel(?:\s+and\s+related\s+taxes)?|fuel\s+(?:and\s+oil(?:\s+expense)?|expense|costs?)|jet\s+fuel(?:\s+(?:expense|costs?))?)\b/i.test(
      lNoParen,
    ) &&
    !/\b(?:hedge|hedging|derivative|settlement|gain|loss|burn|gallons?|lit(?:er|re)s?|price|per\s+asm|per\s+ask)\b/i.test(lNoParen)
  ) {
    return { key: "FUEL_EXPENSE", isPrimary: isPrimaryTotal || /^aircraft\s+fuel(?:\s+and\s+related\s+taxes)?$/i.test(lNoParen) };
  }
  // RT55-08: Exclude component operating expense sub-lines from TOTAL_OPEX!
  if (
    /\b(?:total\s+operating\s+expenses?|operating\s+expenses?)\b/i.test(lNoParen) &&
    !/\b(?:other\s+operating|ex(?:cluding)?\.?\s*fuel|fuel|salaries|wages|maintenance|depreciation|landing|aircraft\s+rent|passenger\s+service|sales|marketing|distribution|ground\s+handling|regional\s+capacity|capacity\s+purchase|profit\s+sharing|special\s+items?)\b/i.test(
      lNoParen,
    ) &&
    !isSubSegment
  ) {
    return { key: "TOTAL_OPEX", isPrimary: isPrimaryTotal };
  }
  if (/\b(?:operating\s+income|operating\s+profit|\bebit\b)\b/i.test(lNoParen) && !/\b(?:ebitda|ebitdar|margin|non[\s-]*operating|adjusted)\b/i.test(lNoParen)) {
    return { key: "OPERATING_INCOME", isPrimary: true };
  }
  // RT55-08: Include "Depreciation, Amortization and Impairment"!
  if (/\b(?:depreciation\s*,?\s*(?:and\s+|&\s+)?amortization(?:\s+(?:and|&)\s+impairment)?|\bd&a\b)\b/i.test(lNoParen)) {
    return { key: "DA", isPrimary: true };
  }
  // RT55-08: GAAP EBITDA/EBITDAR has primary priority over Adjusted EBITDA/EBITDAR!
  if (/\b(?:adjusted\s+)?ebitdar\b/i.test(lNoParen)) {
    return { key: "EBITDAR", isPrimary: !/\badjusted\b/i.test(lNoParen) };
  }
  if (/\b(?:adjusted\s+)?ebitda\b/i.test(lNoParen)) {
    return { key: "EBITDA", isPrimary: !/\badjusted\b/i.test(lNoParen) };
  }
  if (/\b(?:aircraft\s+rent|aircraft\s+operating\s+lease\s+(?:expense|rent)|fleet\s+lease\s+rent)\b/i.test(lNoParen)) {
    return { key: "AIRCRAFT_RENT", isPrimary: true };
  }
  if (/\b(?:adjusted\s+(?:total\s+)?debt|lease[\s-]*adjusted\s+(?:total\s+)?debt)\b/i.test(lNoParen) && !/\bnet\s+debt\b/i.test(lNoParen)) {
    const capMatch = /\b([78])x\b/i.exec(lNoParen);
    return { key: "ADJUSTED_DEBT", isPrimary: true, capRentMultiple: capMatch ? Number(capMatch[1]) : undefined };
  }
  if (/\b(?:(?:capitalized\s+)?aircraft\s+lease\s+liabilities|operating\s+lease\s+liabilities(?:\s*-\s*aircraft)?|capitalized\s+aircraft\s+leases(?:\s*\(\s*[78]x\s*\))?)\b/i.test(lNoParen)) {
    return { key: "AIRCRAFT_LEASE_LIAB", isPrimary: true };
  }
  if (/\b(?:total\s+(?:on[\s-]*balance[\s-]*sheet\s+)?debt|total\s+debt\s+and\s+finance\s+leases)\b/i.test(lNoParen) && !/\bnet\s+debt\b/i.test(lNoParen)) {
    return { key: "TOTAL_DEBT", isPrimary: isPrimaryTotal };
  }

  return null;
}

interface ExtractedCell {
  value: number;
  rawValue: number;
  label: string;
  isDollarsUnit?: boolean;
  wasScaledFromDollars?: boolean;
  capRentMultiple?: number;
  ref: AirlineCellRef;
}

function findHeaderRowAndPeriods(sheet: XlsxSheetModel): {
  headerRow: number;
  periodCols: Array<{ col: number; label: string }>;
  labelCol: number;
} | null {
  const maxScanRows = Math.min(sheet.rowCount, 12);
  let bestRow = -1;
  let bestPeriods: Array<{ col: number; label: string }> = [];
  let bestLabelCol = 0;

  for (let r = 0; r < maxScanRows; r++) {
    const periods: Array<{ col: number; label: string }> = [];
    for (let c = 0; c < Math.min(sheet.colCount, 64); c++) {
      const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
      if (!cell) continue;
      const raw = cell.evaluatedValue ?? cell.cachedValue;
      const text =
        typeof raw === "string"
          ? raw.trim()
          : typeof raw === "number" && Number.isInteger(raw) && raw >= 1990 && raw <= 2099
            ? String(raw)
            : "";
      if (!text) continue;
      if (parseAirPeriodOrder(text)) {
        periods.push({ col: c, label: text });
      }
    }
    if (periods.length > bestPeriods.length) {
      bestRow = r;
      bestPeriods = periods;
      const firstPeriodCol = periods[0]!.col;
      if (firstPeriodCol <= 0) {
        bestLabelCol = 1;
      } else {
        let bestCol = 0;
        let bestCount = -1;
        for (let lc = 0; lc < firstPeriodCol; lc++) {
          let cnt = 0;
          for (let rr = r + 1; rr < Math.min(sheet.rowCount, r + 55); rr++) {
            const c = sheet.cells.get(`${colIdxToLetters(lc)}${rr + 1}`);
            const v = c?.evaluatedValue ?? c?.cachedValue;
            if (typeof v === "string" && v.trim().length > 1) cnt++;
          }
          if (cnt > bestCount) {
            bestCount = cnt;
            bestCol = lc;
          }
        }
        bestLabelCol = bestCol;
      }
    }
  }
  if (bestRow < 0 || bestPeriods.length === 0) return null;
  return { headerRow: bestRow, periodCols: bestPeriods, labelCol: bestLabelCol };
}

function emptyReport(sourceName: string, currency: string, warnings: string[]): AirlineAuditReport {
  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency,
    overallStatus: "INCOMPLETE",
    metrics: {
      standardLabel: "DOT Form 41 / US GAAP",
      capacityUnit: "ASM",
      periodCount: 0,
      hasUnitRev: false,
      hasUnitCostFuel: false,
      hasEbitdarFleet: false,
    },
    schedule: [],
    checks: [],
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    warnings,
  };
}

export function runAirlineFleetAudit(
  input: { xlsxModel?: XlsxWorkbookModel; pdfModel?: PdfExtractionResult },
  opts?: AirlineAuditOptions,
): AirlineAuditReport {
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "unknown";
  const warnings: string[] = [];
  const safeMat =
    opts?.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : undefined;
  const wbCurrency = opts?.currency?.toUpperCase() ?? "USD";

  if (!wb || wb.sheets.length === 0) {
    return emptyReport(sourceName, wbCurrency, warnings);
  }

  const checks: AirlineAuditCheck[] = [];
  const schedule: AirlinePeriodSchedule[] = [];
  let checkSeq = 1;
  const pushCheck = (c: Omit<AirlineAuditCheck, "id">) => {
    checks.push({ id: `AIR-${checkSeq++}`, ...c });
  };

  let anySheetMatched = false;
  let hasUnitRev = false;
  let hasUnitCostFuel = false;
  let hasEbitdarFleet = false;
  let hasAnyIata = false;
  let hasAnyUs = false;
  let primaryCurrency: string | null = opts?.currency?.toUpperCase() ?? null;
  let primaryCapUnit: "ASM" | "ASK" = "ASM";
  let primarySheetName: string | null = null;
  const seenCurrencies = new Set<string>();

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;

    const headerInfo = findHeaderRowAndPeriods(sheet);
    if (!headerInfo) continue;

    const bannerParts: string[] = [sheet.name];
    for (let r = 0; r <= Math.min(sheet.rowCount - 1, headerInfo.headerRow); r++) {
      for (let c = 0; c < Math.min(sheet.colCount, 12); c++) {
        const cell = sheet.cells.get(`${colIdxToLetters(c)}${r + 1}`);
        if (!cell) continue;
        const v = cell.evaluatedValue ?? cell.cachedValue;
        if (typeof v === "string" && v.trim()) bannerParts.push(v.trim());
      }
    }
    const bannerText = bannerParts.join(" ");
    const sheetContext = isAirlineContext(bannerText);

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

    const matchedRows: Array<{
      row: number;
      label: string;
      key: AirKey;
      isPrimary: boolean;
      isDollarsUnit?: boolean;
      isMetricCap?: boolean;
      isLiterFuel?: boolean;
      capRentMultiple?: number;
      sectionMoneyScale?: number;
      sectionVolumeScale?: number;
    }> = [];
    const distinctKeys = new Set<AirKey>();
    // RT55-07: Track monetary section scale and volume section scale SEPARATELY!
    let activeSectionMoneyScale: number | undefined = undefined;
    let activeSectionVolumeScale: number | undefined = undefined;
    let consecutiveBlanks = 0;

    for (let r = headerInfo.headerRow + 1; r < sheet.rowCount; r++) {
      const lblCell = sheet.cells.get(`${colIdxToLetters(headerInfo.labelCol)}${r + 1}`);
      const lbl = lblCell ? String(lblCell.evaluatedValue ?? lblCell.cachedValue ?? "").trim() : "";
      if (!lbl) {
        consecutiveBlanks++;
        if (consecutiveBlanks >= 2) {
          activeSectionMoneyScale = undefined;
          activeSectionVolumeScale = undefined;
        }
        continue;
      }
      consecutiveBlanks = 0;

      const rowHasNumericData = periodCols.some((pc) => {
        const c = sheet.cells.get(`${colIdxToLetters(pc.col)}${r + 1}`);
        return cellNumericValue(c) !== null || cellErrorCode(c) !== null;
      });
      if (!rowHasNumericData) {
        const isVolHeader = /\b(?:capacity|traffic|asms?|rpms?|asks?|rpks?|fleet|block\s+hours|fuel\s+volume|gallons?|lit(?:er|re)s?)\b/i.test(lbl);
        const secMoney = inferMoneyScaleFromText(lbl);
        const secVol = inferVolumeScaleFromText(lbl);
        if (/\b(?:actual|full\s+(?:usd|eur|gbp|dollars?|units?)|exact\s+units?|unscaled)\b/i.test(lbl)) {
          activeSectionMoneyScale = 1;
          activeSectionVolumeScale = 1;
        } else if (isVolHeader) {
          activeSectionVolumeScale = secVol ?? undefined;
          if (secMoney !== 1 && !/\b(?:millions?|billions?|thousands?)\b/i.test(lbl.replace(/[$€£¥₹₩]/g, ""))) {
            activeSectionMoneyScale = secMoney;
          } else if (/[$€£¥₹₩]|\b(?:usd|eur|gbp|jpy)\b/i.test(lbl) && secMoney !== 1) {
            activeSectionMoneyScale = secMoney;
          }
        } else {
          activeSectionMoneyScale = secMoney !== 1 ? secMoney : undefined;
          activeSectionVolumeScale = undefined;
        }
        continue;
      }

      const cls = classifyAirlineRow(lbl);
      if (cls) {
        matchedRows.push({
          row: r,
          label: lbl,
          key: cls.key,
          isPrimary: cls.isPrimary,
          isDollarsUnit: cls.isDollarsUnit,
          isMetricCap: cls.isMetricCap,
          isLiterFuel: cls.isLiterFuel,
          capRentMultiple: cls.capRentMultiple,
          sectionMoneyScale: activeSectionMoneyScale,
          sectionVolumeScale: activeSectionVolumeScale,
        });
        distinctKeys.add(cls.key);
      }
    }

    // RT55-10: Require genuine aviation/fleet-specific anchor — never trigger on restaurants/casinos/hospitals (EBITDAR) or power utilities (Load Factor) alone!
    const minKeys = sheetContext ? 2 : 3;
    const hasHardAviationAnchor =
      distinctKeys.has("ASM") ||
      distinctKeys.has("RPM") ||
      distinctKeys.has("RASM") ||
      distinctKeys.has("PRASM") ||
      distinctKeys.has("CASM") ||
      distinctKeys.has("CASM_EX_FUEL") ||
      distinctKeys.has("AIRCRAFT_RENT") ||
      distinctKeys.has("AIRCRAFT_LEASE_LIAB") ||
      distinctKeys.has("FUEL_GALLONS") ||
      distinctKeys.has("AVG_AIRCRAFT") ||
      distinctKeys.has("BLOCK_HOURS") ||
      distinctKeys.has("DAILY_UTILIZATION");
    const hasCoreAnchor = hasHardAviationAnchor || (sheetContext && (distinctKeys.has("LOAD_FACTOR") || distinctKeys.has("EBITDAR")));
    if (distinctKeys.size < minKeys || !hasCoreAnchor) continue;

    anySheetMatched = true;
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText);
    const sheetVolScale = inferVolumeScaleFromText(bannerText) ?? sheetMoneyScale;
    const effectiveMaxMoneyScale = Math.max(
      sheetMoneyScale,
      ...matchedRows.map((mr) =>
        PCT_KEYS.has(mr.key) || CENTS_UNIT_KEYS.has(mr.key) || RATIO_OR_RATE_KEYS.has(mr.key) || VOL_CAPACITY_KEYS.has(mr.key) || FUEL_VOL_KEYS.has(mr.key) || HOURS_KEYS.has(mr.key)
          ? 1
          : Math.max(mr.sectionMoneyScale ?? 1, inferMoneyScaleFromText(mr.label)),
      ),
    );
    const sheetCurrency = opts?.currency?.toUpperCase() ?? detectCurrencyFromText(bannerText) ?? wbCurrency;
    const subunitFactor = unitSubunitFactor(sheetCurrency);
    seenCurrencies.add(sheetCurrency);
    if (!primaryCurrency) primaryCurrency = sheetCurrency;

    const sheetMetric = isIataMetricContext(bannerText) || matchedRows.some((mr) => mr.isMetricCap);
    const sheetUs = isUsAirlineContext(bannerText);
    const capUnit: "ASM" | "ASK" = sheetMetric && !sheetUs ? "ASK" : "ASM";
    const fuelUnit: "gal" | "L" = matchedRows.some((mr) => mr.isLiterFuel) ? "L" : "gal";
    if (!primarySheetName) {
      primarySheetName = sheet.name;
      primaryCapUnit = capUnit;
    }
    if (sheetMetric && !sheetUs) hasAnyIata = true;
    else if (sheetMetric && sheetUs) {
      hasAnyIata = true;
      hasAnyUs = true;
    } else {
      hasAnyUs = true;
    }

    const moneyTol = safeMat !== undefined ? safeMat : Math.max(0.01 * effectiveMaxMoneyScale, 1);
    const tolMoney = (exp: number, act: number) => Math.max(moneyTol, 1e-9 * Math.max(1, effectiveMaxMoneyScale, Math.abs(exp), Math.abs(act)));
    const tolPct = 0.0015; // 15 bps display rounding
    const tolUnit = 0.025; // 0.025 cents/ASM (or ¥0.025/ASK) display rounding
    const tolMult = 0.025; // 0.025x leverage display rounding
    const tolHrs = 0.05; // 0.05 hrs/day display rounding

    for (let pcIdx = 0; pcIdx < periodCols.length; pcIdx++) {
      const pc = periodCols[pcIdx]!;
      const period = pc.label;
      const colLet = colIdxToLetters(pc.col);
      const m = new Map<AirKey, ExtractedCell>();
      const mPrimary = new Map<AirKey, boolean>();
      const errKeys = new Set<AirKey>();

      for (const mr of matchedRows) {
        const addr = `${colLet}${mr.row + 1}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const err = cellErrorCode(cell);
        if (err) {
          errKeys.add(mr.key);
          pushCheck({
            kind: "AIR_EVAL_ERROR",
            accountKey: `${mr.key}_ERR`,
            sheet: sheet.name,
            period,
            title: `Formula Error (${err}) on ${mr.label} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "Finite numeric value",
            formattedActual: err,
            detail: `Cell ${sheet.name}!${addr} (${mr.label}) evaluated to ${err} — halts affected airline/fleet checks.`,
            refs: [{ sheet: sheet.name, address: addr, label: mr.label }],
          });
          continue;
        }
        const isPct = PCT_KEYS.has(mr.key);
        const rawNum = cellNumericValue(cell, isPct, mr.key === "LOAD_FACTOR");
        if (rawNum === null) continue;
        let val: number;
        let wasScaledFromDollars = false;
        if (isPct || RATIO_OR_RATE_KEYS.has(mr.key)) {
          val = rawNum;
        } else if (CENTS_UNIT_KEYS.has(mr.key)) {
          if (subunitFactor === 1) {
            // RT55-02: Zero-decimal currencies (JPY/KRW) have NO cents subunit — keep raw yen/won per ASM/ASK!
            val = rawNum;
          } else {
            // RT55-01: Unit-context cents detection (NEVER match 'c' in CASM/CASK/Cost/CAD/CHF/CNY!)
            const evalOrCached = cell.evaluatedValue ?? cell.cachedValue;
            const rawStr = typeof evalOrCached === "string" ? evalOrCached : "";
            const hasExplicitCents =
              /¢|\b(?:cents?|pence|paise)\b|\(\s*[cp]\s*\)|[\d.]\s*[cp]\b/i.test(`${mr.label} ${rawStr}`);
            const hasExplicitDollars =
              Boolean(mr.isDollarsUnit) ||
              (/(?:[$€£₹]|C\$|A\$|S\$|HK\$)/i.test(rawStr) && !hasExplicitCents);
            if (hasExplicitDollars || (!hasExplicitCents && mr.key !== "UNIT_SPREAD" && Math.abs(rawNum) > 0 && Math.abs(rawNum) < 0.6)) {
              val = rawNum * subunitFactor;
              wasScaledFromDollars = true;
            } else {
              val = rawNum;
            }
          }
        } else if (VOL_CAPACITY_KEYS.has(mr.key) || FUEL_VOL_KEYS.has(mr.key) || HOURS_KEYS.has(mr.key)) {
          const localVolScale = inferVolumeScaleFromText(mr.label);
          if (localVolScale !== null) {
            val = rawNum * localVolScale;
          } else if (HOURS_KEYS.has(mr.key)) {
            val = rawNum * (mr.sectionVolumeScale ?? 1);
          } else {
            val = rawNum * (mr.sectionVolumeScale ?? sheetVolScale);
          }
        } else {
          const localScale = inferMoneyScaleFromText(mr.label);
          val = rawNum * (localScale !== 1 ? localScale : mr.sectionMoneyScale ?? sheetMoneyScale);
        }
        if (m.has(mr.key)) {
          if (mr.isPrimary && !mPrimary.get(mr.key)) {
            m.set(mr.key, {
              value: val,
              rawValue: rawNum,
              label: mr.label,
              isDollarsUnit: mr.isDollarsUnit,
              wasScaledFromDollars,
              capRentMultiple: mr.capRentMultiple,
              ref: { sheet: sheet.name, address: addr, label: mr.label },
            });
            mPrimary.set(mr.key, true);
            continue;
          }
          warnings.push(`Sheet "${sheet.name}" (${period}) has duplicate row matching ${mr.key} ("${mr.label}") — keeping first occurrence.`);
          continue;
        }
        m.set(mr.key, {
          value: val,
          rawValue: rawNum,
          label: mr.label,
          isDollarsUnit: mr.isDollarsUnit,
          wasScaledFromDollars,
          capRentMultiple: mr.capRentMultiple,
          ref: { sheet: sheet.name, address: addr, label: mr.label },
        });
        mPrimary.set(mr.key, mr.isPrimary);
      }

      if (m.size === 0 && errKeys.size === 0) continue;
      // RT55-01: Let unlabeled UNIT_SPREAD inherit the sheet's RASM/CASM dollar-to-cents convention!
      const spreadCell = m.get("UNIT_SPREAD");
      const rasmEntry = m.get("RASM");
      const casmEntry = m.get("CASM");
      if (
        subunitFactor === 100 &&
        spreadCell &&
        !spreadCell.wasScaledFromDollars &&
        !/¢|\b(?:cents?|pence|paise)\b|\(\s*[cp]\s*\)/i.test(spreadCell.label) &&
        (rasmEntry?.wasScaledFromDollars || casmEntry?.wasScaledFromDollars) &&
        Math.abs(spreadCell.value) < 0.6
      ) {
        spreadCell.value *= 100;
        spreadCell.wasScaledFromDollars = true;
      }

      const hasErr = (...keys: AirKey[]) => keys.some((k) => errKeys.has(k));
      const pMeta = parseAirPeriodOrder(period);
      const daysInPeriod = pMeta?.daysInPeriod ?? 365;
      const periodsPerYear = pMeta?.periodsPerYear ?? 1;

      const asm = m.get("ASM");
      const rpm = m.get("RPM");
      const lf = m.get("LOAD_FACTOR");
      const passRev = m.get("PASSENGER_REV");
      const cargoRev = m.get("CARGO_REV");
      const otherRev = m.get("OTHER_REV");
      const totRev = m.get("TOTAL_REV");
      const yieldCell = m.get("YIELD");
      const prasm = m.get("PRASM");
      const rasm = m.get("RASM");
      const totOpEx = m.get("TOTAL_OPEX");
      const fuelExp = m.get("FUEL_EXPENSE");
      const fuelGal = m.get("FUEL_GALLONS");
      const fuelPrice = m.get("AVG_FUEL_PRICE");
      const casm = m.get("CASM");
      const casmExFuel = m.get("CASM_EX_FUEL");
      const unitSpread = m.get("UNIT_SPREAD");
      const opInc = m.get("OPERATING_INCOME");
      const da = m.get("DA");
      const ebitda = m.get("EBITDA");
      const acRent = m.get("AIRCRAFT_RENT");
      const ebitdar = m.get("EBITDAR");
      const ebitdarIsAnn = ebitdar ? /\b(?:annualized|run[\s-]*rate|ltm|ttm)\b/i.test(ebitdar.label) : false;
      const ebitdarMargin = m.get("EBITDAR_MARGIN");
      const totDebt = m.get("TOTAL_DEBT");
      const leaseLiab = m.get("AIRCRAFT_LEASE_LIAB");
      const adjDebt = m.get("ADJUSTED_DEBT");
      const adjLev = m.get("ADJ_DEBT_EBITDAR");
      const avgAc = m.get("AVG_AIRCRAFT");
      const blockHrs = m.get("BLOCK_HOURS");
      const dailyUtil = m.get("DAILY_UTILIZATION");

      schedule.push({
        sheet: sheet.name,
        currency: sheetCurrency,
        capacityUnit: capUnit,
        fuelUnit,
        period,
        periodIndex: schedule.length,
        daysInPeriod,
        periodsPerYear,
        moneyTol,
        asm: asm?.value,
        rpm: rpm?.value,
        loadFactor: lf?.value,
        passengerRevenue: passRev?.value,
        cargoRevenue: cargoRev?.value,
        otherRevenue: otherRev?.value,
        totalRevenue: totRev?.value,
        passengerYieldCents: yieldCell?.value,
        prasmCents: prasm?.value,
        rasmCents: rasm?.value,
        totalOpEx: totOpEx?.value,
        fuelExpense: fuelExp?.value,
        fuelGallons: fuelGal?.value,
        avgFuelPrice: fuelPrice?.value,
        casmCents: casm?.value,
        casmExFuelCents: casmExFuel?.value,
        unitSpreadCents: unitSpread?.value,
        operatingIncome: opInc?.value,
        da: da?.value,
        ebitda: ebitda?.value,
        aircraftRent: acRent?.value,
        ebitdar: ebitdar?.value,
        ebitdarIsAnnualized: ebitdarIsAnn,
        ebitdarMargin: ebitdarMargin?.value,
        totalDebt: totDebt?.value,
        aircraftLeaseLiab: leaseLiab?.value,
        adjustedDebt: adjDebt?.value,
        adjustedDebtToEbitdar: adjLev?.value,
        avgAircraft: avgAc?.value,
        blockHours: blockHrs?.value,
        dailyUtilizationHrs: dailyUtil?.value,
        refs: Array.from(m.values()).map((v) => v.ref),
      });

      // Domain Guards (RT55-09: complete domain bounds!)
      const guardPositive = (cell: ExtractedCell | undefined, key: AirKey, name: string, kind: AirlineCheckKind, fmtFn: (v: number) => string) => {
        if (!hasErr(key) && cell && cell.value <= 0) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Non-Positive ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: "> 0",
            formattedActual: fmtFn(cell.value),
            detail: `${name} (${fmtFn(cell.value)}) must be strictly positive.`,
            refs: [cell.ref],
          });
        }
      };
      const guardNonNeg = (cell: ExtractedCell | undefined, key: AirKey, name: string, kind: AirlineCheckKind, fmtFn: (v: number) => string) => {
        if (!hasErr(key) && cell && cell.value < -1e-6) {
          pushCheck({
            kind,
            accountKey: `${key}_DOMAIN`,
            sheet: sheet.name,
            period,
            title: `Invalid Negative ${name} (${period})`,
            status: "FAIL",
            severity: "RED",
            formattedExpected: ">= 0",
            formattedActual: fmtFn(cell.value),
            detail: `${name} (${fmtFn(cell.value)}) cannot be negative.`,
            refs: [cell.ref],
          });
        }
      };
      const fmtNum = (v: number) => v.toLocaleString("en-US", { maximumFractionDigits: 2 });
      const fmtCcyLocal = (v: number) => fmtCurrency(v, sheetCurrency);
      const fmtUnitLocal = (v: number) => fmtUnitSubunit(v, sheetCurrency);
      const rpkLbl = capUnit === "ASK" ? "RPK" : "RPM";
      const prasmLbl = capUnit === "ASK" ? "PRASK" : "PRASM";
      const rasmLbl = capUnit === "ASK" ? "RASK" : "RASM";
      const casmLbl = capUnit === "ASK" ? "CASK" : "CASM";

      guardPositive(asm, "ASM", `Capacity (${capUnit})`, "AIR_UNIT_REVENUE_PROOF", fmtNum);
      guardNonNeg(rpm, "RPM", `Traffic (${rpkLbl})`, "AIR_UNIT_REVENUE_PROOF", fmtNum);
      guardPositive(totRev, "TOTAL_REV", "Total Operating Revenue", "AIR_UNIT_REVENUE_PROOF", fmtCcyLocal);
      guardNonNeg(yieldCell, "YIELD", "Passenger Yield", "AIR_UNIT_REVENUE_PROOF", fmtUnitLocal);
      guardNonNeg(prasm, "PRASM", prasmLbl, "AIR_UNIT_REVENUE_PROOF", fmtUnitLocal);
      guardNonNeg(rasm, "RASM", rasmLbl, "AIR_UNIT_REVENUE_PROOF", fmtUnitLocal);
      guardNonNeg(casm, "CASM", casmLbl, "AIR_UNIT_COST_FUEL_PROOF", fmtUnitLocal);
      guardNonNeg(casmExFuel, "CASM_EX_FUEL", `${casmLbl}-ex Fuel`, "AIR_UNIT_COST_FUEL_PROOF", fmtUnitLocal);
      guardNonNeg(fuelGal, "FUEL_GALLONS", `Fuel Volume (${fuelUnit})`, "AIR_UNIT_COST_FUEL_PROOF", fmtNum);
      guardNonNeg(fuelPrice, "AVG_FUEL_PRICE", `Average Fuel Price`, "AIR_UNIT_COST_FUEL_PROOF", (v) => fmtRate(v, sheetCurrency, fuelUnit));
      guardNonNeg(totDebt, "TOTAL_DEBT", "Total Debt", "AIR_EBITDAR_FLEET_PROOF", fmtCcyLocal);
      guardNonNeg(leaseLiab, "AIRCRAFT_LEASE_LIAB", "Aircraft Lease Liabilities", "AIR_EBITDAR_FLEET_PROOF", fmtCcyLocal);
      guardPositive(avgAc, "AVG_AIRCRAFT", "Average Operating Aircraft", "AIR_EBITDAR_FLEET_PROOF", fmtNum);
      guardNonNeg(blockHrs, "BLOCK_HOURS", "Block Hours", "AIR_EBITDAR_FLEET_PROOF", fmtNum);

      if (!hasErr("RPM", "ASM") && rpm && asm && asm.value > 1e-6 && rpm.value > asm.value * 1.0001) {
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "RPM_EXCEEDS_ASM_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Impossible Traffic > Capacity (${rpkLbl} > ${capUnit}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `<= ${fmtNum(asm.value)}`,
          formattedActual: fmtNum(rpm.value),
          detail: `${rpkLbl} (${fmtNum(rpm.value)}) exceeds ${capUnit} (${fmtNum(asm.value)}), implying Load Factor > 100%.`,
          refs: [rpm.ref, asm.ref],
        });
      }
      if (!hasErr("FUEL_EXPENSE", "TOTAL_OPEX") && fuelExp && totOpEx && Math.abs(totOpEx.value) > 1e-6 && Math.abs(fuelExp.value) > Math.abs(totOpEx.value) + moneyTol) {
        pushCheck({
          kind: "AIR_UNIT_COST_FUEL_PROOF",
          accountKey: "FUEL_EXCEEDS_OPEX_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Impossible Aircraft Fuel > Total OpEx (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: `<= ${fmtCurrency(Math.abs(totOpEx.value), sheetCurrency)}`,
          formattedActual: fmtCurrency(Math.abs(fuelExp.value), sheetCurrency),
          detail: `Aircraft Fuel (${fmtCurrency(Math.abs(fuelExp.value), sheetCurrency)}) exceeds Total Operating Expenses (${fmtCurrency(Math.abs(totOpEx.value), sheetCurrency)}).`,
          refs: [fuelExp.ref, totOpEx.ref],
        });
      }
      if (!hasErr("LOAD_FACTOR") && lf && (lf.value < 0 || lf.value > 1.0001)) {
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "LOAD_FACTOR_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Impossible Load Factor (${fmtPct(lf.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "0.00% .. 100.00%",
          formattedActual: fmtPct(lf.value),
          detail: `Passenger Load Factor (${fmtPct(lf.value)}) cannot exceed 100% or be negative.`,
          refs: [lf.ref],
        });
      }
      if (!hasErr("DAILY_UTILIZATION") && dailyUtil && (dailyUtil.value < 0 || dailyUtil.value > 24.0001)) {
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "DAILY_UTILIZATION_DOMAIN",
          sheet: sheet.name,
          period,
          title: `Impossible Daily Aircraft Utilization (${fmtHours(dailyUtil.value)}) (${period})`,
          status: "FAIL",
          severity: "RED",
          formattedExpected: "0.00 .. 24.00 hrs/day",
          formattedActual: fmtHours(dailyUtil.value),
          detail: `Daily Aircraft Utilization (${fmtHours(dailyUtil.value)}) cannot exceed 24 hours/day or be negative.`,
          refs: [dailyUtil.ref],
        });
      }

      // ── CHECK 1: Traffic, Capacity & Unit Revenue Proofs ──
      const compLf = !hasErr("RPM", "ASM") && rpm && rpm.value >= 0 && asm && asm.value > 1e-6 ? rpm.value / asm.value : undefined;
      if (!hasErr("LOAD_FACTOR") && lf && compLf !== undefined) {
        hasUnitRev = true;
        const ok = Math.abs(lf.value - compLf) <= tolPct;
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "AIR_LOAD_FACTOR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Passenger Load Factor Proof (${period})` : `Passenger Load Factor Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compLf,
          actualValue: lf.value,
          formattedExpected: fmtPct(compLf),
          formattedActual: fmtPct(lf.value),
          detail: ok
            ? `${rpkLbl} ÷ ${capUnit} ties to Passenger Load Factor (${fmtPct(lf.value)}).`
            : `Expected Load Factor ${fmtPct(compLf)}, but schedule reports ${fmtPct(lf.value)}.`,
          refs: [rpm!.ref, asm!.ref, lf.ref],
        });
      }

      const revComps = [passRev, cargoRev, otherRev].filter((x): x is ExtractedCell => Boolean(x));
      if (!hasErr("PASSENGER_REV", "CARGO_REV", "OTHER_REV", "TOTAL_REV") && totRev && passRev && revComps.length >= 2) {
        hasUnitRev = true;
        const expTotRev = revComps.reduce((acc, c) => acc + c.value, 0);
        const ok = Math.abs(totRev.value - expTotRev) <= tolMoney(expTotRev, totRev.value);
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "AIR_REV_BRIDGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Operating Revenue Bridge Proof (${period})` : `Operating Revenue Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expTotRev,
          actualValue: totRev.value,
          formattedExpected: fmtCurrency(expTotRev, sheetCurrency),
          formattedActual: fmtCurrency(totRev.value, sheetCurrency),
          detail: ok
            ? `Passenger + Cargo + Other Revenue ties to Total Operating Revenue (${fmtCurrency(totRev.value, sheetCurrency)}).`
            : `Expected Total Operating Revenue ${fmtCurrency(expTotRev, sheetCurrency)}, but schedule reports ${fmtCurrency(totRev.value, sheetCurrency)}.`,
          refs: [...revComps.map((c) => c.ref), totRev.ref],
        });
      }

      const compYield = !hasErr("PASSENGER_REV", "RPM") && passRev && rpm && rpm.value > 1e-6 ? (passRev.value / rpm.value) * subunitFactor : undefined;
      if (!hasErr("YIELD") && yieldCell && compYield !== undefined) {
        hasUnitRev = true;
        const ok = Math.abs(yieldCell.value - compYield) <= tolUnit;
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "AIR_YIELD_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Passenger Yield Proof (${period})` : `Passenger Yield Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compYield,
          actualValue: yieldCell.value,
          formattedExpected: fmtUnitSubunit(compYield, sheetCurrency),
          formattedActual: fmtUnitSubunit(yieldCell.value, sheetCurrency),
          detail: ok
            ? `Passenger Revenue (${fmtCurrency(passRev!.value, sheetCurrency)}) ÷ ${rpkLbl} ties to Yield (${fmtUnitSubunit(yieldCell.value, sheetCurrency)}).`
            : `Expected Passenger Yield ${fmtUnitSubunit(compYield, sheetCurrency)}, but schedule reports ${fmtUnitSubunit(yieldCell.value, sheetCurrency)}.`,
          refs: [passRev!.ref, rpm!.ref, yieldCell.ref],
        });
      }

      const compPrasm = !hasErr("PASSENGER_REV", "ASM") && passRev && asm && asm.value > 1e-6 ? (passRev.value / asm.value) * subunitFactor : undefined;
      if (!hasErr("PRASM") && prasm && compPrasm !== undefined) {
        hasUnitRev = true;
        const ok = Math.abs(prasm.value - compPrasm) <= tolUnit;
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "AIR_PRASM_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${prasmLbl} (Passenger Unit Revenue) Proof (${period})` : `${prasmLbl} Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compPrasm,
          actualValue: prasm.value,
          formattedExpected: fmtUnitSubunit(compPrasm, sheetCurrency),
          formattedActual: fmtUnitSubunit(prasm.value, sheetCurrency),
          detail: ok
            ? `Passenger Revenue (${fmtCurrency(passRev!.value, sheetCurrency)}) ÷ ${capUnit} ties to ${prasmLbl} (${fmtUnitSubunit(prasm.value, sheetCurrency)}).`
            : `Expected ${prasmLbl} ${fmtUnitSubunit(compPrasm, sheetCurrency)}, but schedule reports ${fmtUnitSubunit(prasm.value, sheetCurrency)}.`,
          refs: [passRev!.ref, asm!.ref, prasm.ref],
        });
      } else if (!hasErr("PRASM", "LOAD_FACTOR", "YIELD") && prasm && lf && yieldCell) {
        hasUnitRev = true;
        const expPrasm = lf.value * yieldCell.value;
        const ok = Math.abs(prasm.value - expPrasm) <= tolUnit;
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "AIR_PRASM_YIELD_LF_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${prasmLbl} = Load Factor × Yield Proof (${period})` : `${prasmLbl} = Load Factor × Yield Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expPrasm,
          actualValue: prasm.value,
          formattedExpected: fmtUnitSubunit(expPrasm, sheetCurrency),
          formattedActual: fmtUnitSubunit(prasm.value, sheetCurrency),
          detail: ok
            ? `Load Factor (${fmtPct(lf.value)}) × Yield (${fmtUnitSubunit(yieldCell.value, sheetCurrency)}) ties to ${prasmLbl} (${fmtUnitSubunit(prasm.value, sheetCurrency)}).`
            : `Expected ${prasmLbl} ${fmtUnitSubunit(expPrasm, sheetCurrency)}, but schedule reports ${fmtUnitSubunit(prasm.value, sheetCurrency)}.`,
          refs: [lf.ref, yieldCell.ref, prasm.ref],
        });
      }

      const compRasm = !hasErr("TOTAL_REV", "ASM") && totRev && asm && asm.value > 1e-6 ? (totRev.value / asm.value) * subunitFactor : undefined;
      if (!hasErr("RASM") && rasm && compRasm !== undefined) {
        hasUnitRev = true;
        const ok = Math.abs(rasm.value - compRasm) <= tolUnit;
        pushCheck({
          kind: "AIR_UNIT_REVENUE_PROOF",
          accountKey: "AIR_RASM_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${rasmLbl} (Total Unit Revenue) Proof (${period})` : `${rasmLbl} Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compRasm,
          actualValue: rasm.value,
          formattedExpected: fmtUnitSubunit(compRasm, sheetCurrency),
          formattedActual: fmtUnitSubunit(rasm.value, sheetCurrency),
          detail: ok
            ? `Total Operating Revenue (${fmtCurrency(totRev!.value, sheetCurrency)}) ÷ ${capUnit} ties to ${rasmLbl} (${fmtUnitSubunit(rasm.value, sheetCurrency)}).`
            : `Expected ${rasmLbl} ${fmtUnitSubunit(compRasm, sheetCurrency)}, but schedule reports ${fmtUnitSubunit(rasm.value, sheetCurrency)}.`,
          refs: [totRev!.ref, asm!.ref, rasm.ref],
        });
      }

      // ── CHECK 2: Unit Cost (CASM, CASM-ex Fuel, Unit Spread) & Fuel Economics ──
      const compCasm = !hasErr("TOTAL_OPEX", "ASM") && totOpEx && asm && asm.value > 1e-6 ? (Math.abs(totOpEx.value) / asm.value) * subunitFactor : undefined;
      if (!hasErr("CASM") && casm && compCasm !== undefined) {
        hasUnitCostFuel = true;
        const ok = Math.abs(casm.value - compCasm) <= tolUnit;
        pushCheck({
          kind: "AIR_UNIT_COST_FUEL_PROOF",
          accountKey: "AIR_CASM_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${casmLbl} (Total Unit Cost) Proof (${period})` : `${casmLbl} Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compCasm,
          actualValue: casm.value,
          formattedExpected: fmtUnitSubunit(compCasm, sheetCurrency),
          formattedActual: fmtUnitSubunit(casm.value, sheetCurrency),
          detail: ok
            ? `Total Operating Expenses (${fmtCurrency(Math.abs(totOpEx!.value), sheetCurrency)}) ÷ ${capUnit} ties to ${casmLbl} (${fmtUnitSubunit(casm.value, sheetCurrency)}).`
            : `Expected ${casmLbl} ${fmtUnitSubunit(compCasm, sheetCurrency)}, but schedule reports ${fmtUnitSubunit(casm.value, sheetCurrency)}.`,
          refs: [totOpEx!.ref, asm!.ref, casm.ref],
        });
      }

      const compCasmExFuel =
        !hasErr("TOTAL_OPEX", "FUEL_EXPENSE", "ASM") && totOpEx && fuelExp && asm && asm.value > 1e-6
          ? ((Math.abs(totOpEx.value) - Math.abs(fuelExp.value)) / asm.value) * subunitFactor
          : undefined;
      if (!hasErr("CASM_EX_FUEL") && casmExFuel && compCasmExFuel !== undefined) {
        hasUnitCostFuel = true;
        const ok = Math.abs(casmExFuel.value - compCasmExFuel) <= tolUnit;
        pushCheck({
          kind: "AIR_UNIT_COST_FUEL_PROOF",
          accountKey: "AIR_CASM_EX_FUEL_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `${casmLbl}-ex Fuel Proof (${period})` : `${casmLbl}-ex Fuel Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compCasmExFuel,
          actualValue: casmExFuel.value,
          formattedExpected: fmtUnitSubunit(compCasmExFuel, sheetCurrency),
          formattedActual: fmtUnitSubunit(casmExFuel.value, sheetCurrency),
          detail: ok
            ? `(OpEx ${fmtCurrency(Math.abs(totOpEx!.value), sheetCurrency)} − Fuel ${fmtCurrency(Math.abs(fuelExp!.value), sheetCurrency)}) ÷ ${capUnit} ties to ${casmLbl}-ex Fuel (${fmtUnitSubunit(casmExFuel.value, sheetCurrency)}).`
            : `Expected ${casmLbl}-ex Fuel ${fmtUnitSubunit(compCasmExFuel, sheetCurrency)}, but schedule reports ${fmtUnitSubunit(casmExFuel.value, sheetCurrency)}.`,
          refs: [totOpEx!.ref, fuelExp!.ref, asm!.ref, casmExFuel.ref],
        });
      }

      const effRasm = compRasm ?? (!hasErr("RASM") ? rasm?.value : undefined);
      const effCasm = compCasm ?? (!hasErr("CASM") ? casm?.value : undefined);
      if (!hasErr("UNIT_SPREAD") && unitSpread && effRasm !== undefined && effCasm !== undefined) {
        hasUnitCostFuel = true;
        const expSpread = effRasm - effCasm;
        const ok = Math.abs(unitSpread.value - expSpread) <= tolUnit * 1.5;
        // RT55-13: Include actual source refs (totRev/totOpEx/asm) when effRasm/effCasm came from components!
        const spreadRefs: AirlineCellRef[] = [];
        const addRef = (r?: AirlineCellRef) => {
          if (r && !spreadRefs.some((x) => x.sheet === r.sheet && x.address === r.address)) spreadRefs.push(r);
        };
        if (compRasm !== undefined) {
          addRef(totRev?.ref);
          addRef(asm?.ref);
        } else {
          addRef(rasm?.ref);
        }
        if (compCasm !== undefined) {
          addRef(totOpEx?.ref);
          addRef(asm?.ref);
        } else {
          addRef(casm?.ref);
        }
        addRef(unitSpread.ref);
        pushCheck({
          kind: "AIR_UNIT_COST_FUEL_PROOF",
          accountKey: "AIR_UNIT_SPREAD_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Unit Operating Spread (${rasmLbl} − ${casmLbl}) Proof (${period})` : `Unit Operating Spread Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expSpread,
          actualValue: unitSpread.value,
          formattedExpected: fmtUnitSubunit(expSpread, sheetCurrency),
          formattedActual: fmtUnitSubunit(unitSpread.value, sheetCurrency),
          detail: ok
            ? `${rasmLbl} (${fmtUnitSubunit(effRasm, sheetCurrency)}) − ${casmLbl} (${fmtUnitSubunit(effCasm, sheetCurrency)}) ties to Unit Spread (${fmtUnitSubunit(unitSpread.value, sheetCurrency)}).`
            : `Expected Unit Spread ${fmtUnitSubunit(expSpread, sheetCurrency)}, but schedule reports ${fmtUnitSubunit(unitSpread.value, sheetCurrency)}.`,
          refs: spreadRefs,
        });
      }

      if (!hasErr("FUEL_GALLONS", "AVG_FUEL_PRICE", "FUEL_EXPENSE") && fuelGal && fuelGal.value >= 0 && fuelPrice && fuelPrice.value >= 0 && fuelExp) {
        hasUnitCostFuel = true;
        const expFuel = fuelGal.value * fuelPrice.value;
        const actFuel = Math.abs(fuelExp.value);
        const fuelTol = Math.max(tolMoney(expFuel, actFuel), 0.005 * Math.max(expFuel, actFuel));
        const ok = Math.abs(actFuel - expFuel) <= fuelTol;
        pushCheck({
          kind: "AIR_UNIT_COST_FUEL_PROOF",
          accountKey: "AIR_FUEL_COST_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Aircraft Fuel Volume × Unit Price Proof (${period})` : `Aircraft Fuel Cost Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expFuel,
          actualValue: actFuel,
          formattedExpected: fmtCurrency(expFuel, sheetCurrency),
          formattedActual: fmtCurrency(actFuel, sheetCurrency),
          detail: ok
            ? `Fuel Volume × Avg Price (${fmtRate(fuelPrice.value, sheetCurrency, fuelUnit)}) ties to Aircraft Fuel Expense (${fmtCurrency(actFuel, sheetCurrency)}).`
            : `Expected Aircraft Fuel Expense ${fmtCurrency(expFuel, sheetCurrency)}, but schedule reports ${fmtCurrency(actFuel, sheetCurrency)}.`,
          refs: [fuelGal.ref, fuelPrice.ref, fuelExp.ref],
        });
      }

      // ── CHECK 3: Operating Income, EBITDA, EBITDAR, Adjusted Debt Leverage & Fleet Utilization ──
      if (!hasErr("TOTAL_REV", "TOTAL_OPEX", "OPERATING_INCOME") && totRev && totOpEx && opInc) {
        hasEbitdarFleet = true;
        const expOpInc = totRev.value - Math.abs(totOpEx.value);
        const ok = Math.abs(opInc.value - expOpInc) <= tolMoney(expOpInc, opInc.value);
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_OPER_INC_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Airline Operating Income (EBIT) Proof (${period})` : `Airline Operating Income Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expOpInc,
          actualValue: opInc.value,
          formattedExpected: fmtCurrency(expOpInc, sheetCurrency),
          formattedActual: fmtCurrency(opInc.value, sheetCurrency),
          detail: ok
            ? `Total Revenue (${fmtCurrency(totRev.value, sheetCurrency)}) − Total OpEx (${fmtCurrency(Math.abs(totOpEx.value), sheetCurrency)}) ties to EBIT (${fmtCurrency(opInc.value, sheetCurrency)}).`
            : `Expected Operating Income ${fmtCurrency(expOpInc, sheetCurrency)}, but schedule reports ${fmtCurrency(opInc.value, sheetCurrency)}.`,
          refs: [totRev.ref, totOpEx.ref, opInc.ref],
        });
      }

      if (!hasErr("OPERATING_INCOME", "DA", "EBITDA") && opInc && da && ebitda) {
        hasEbitdarFleet = true;
        const expEbitda = opInc.value + Math.abs(da.value);
        const ok = Math.abs(ebitda.value - expEbitda) <= tolMoney(expEbitda, ebitda.value);
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_EBITDA_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `EBITDA Bridge Proof (${period})` : `EBITDA Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEbitda,
          actualValue: ebitda.value,
          formattedExpected: fmtCurrency(expEbitda, sheetCurrency),
          formattedActual: fmtCurrency(ebitda.value, sheetCurrency),
          detail: ok
            ? `EBIT (${fmtCurrency(opInc.value, sheetCurrency)}) + D&A (${fmtCurrency(Math.abs(da.value), sheetCurrency)}) ties to EBITDA (${fmtCurrency(ebitda.value, sheetCurrency)}).`
            : `Expected EBITDA ${fmtCurrency(expEbitda, sheetCurrency)}, but schedule reports ${fmtCurrency(ebitda.value, sheetCurrency)}.`,
          refs: [opInc.ref, da.ref, ebitda.ref],
        });
      }

      if (!hasErr("EBITDA", "AIRCRAFT_RENT", "EBITDAR") && ebitda && acRent && ebitdar) {
        hasEbitdarFleet = true;
        const expEbitdar = ebitda.value + Math.abs(acRent.value);
        const ok = Math.abs(ebitdar.value - expEbitdar) <= tolMoney(expEbitdar, ebitdar.value);
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_EBITDAR_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `EBITDAR (EBITDA + Aircraft Rent) Proof (${period})` : `EBITDAR Bridge Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expEbitdar,
          actualValue: ebitdar.value,
          formattedExpected: fmtCurrency(expEbitdar, sheetCurrency),
          formattedActual: fmtCurrency(ebitdar.value, sheetCurrency),
          detail: ok
            ? `EBITDA (${fmtCurrency(ebitda.value, sheetCurrency)}) + Aircraft Rent (${fmtCurrency(Math.abs(acRent.value), sheetCurrency)}) ties to EBITDAR (${fmtCurrency(ebitdar.value, sheetCurrency)}).`
            : `Expected EBITDAR ${fmtCurrency(expEbitdar, sheetCurrency)}, but schedule reports ${fmtCurrency(ebitdar.value, sheetCurrency)}.`,
          refs: [ebitda.ref, acRent.ref, ebitdar.ref],
        });
      }

      const compEbitdarMargin = !hasErr("EBITDAR", "TOTAL_REV") && ebitdar && totRev && totRev.value > 1e-6 ? ebitdar.value / totRev.value : undefined;
      if (!hasErr("EBITDAR_MARGIN") && ebitdarMargin && compEbitdarMargin !== undefined) {
        hasEbitdarFleet = true;
        const ok = Math.abs(ebitdarMargin.value - compEbitdarMargin) <= tolPct;
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_EBITDAR_MARGIN_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `EBITDAR Margin Proof (${period})` : `EBITDAR Margin Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compEbitdarMargin,
          actualValue: ebitdarMargin.value,
          formattedExpected: fmtPct(compEbitdarMargin),
          formattedActual: fmtPct(ebitdarMargin.value),
          detail: ok
            ? `EBITDAR (${fmtCurrency(ebitdar!.value, sheetCurrency)}) ÷ Total Revenue (${fmtCurrency(totRev!.value, sheetCurrency)}) ties to ${fmtPct(ebitdarMargin.value)}.`
            : `Expected EBITDAR Margin ${fmtPct(compEbitdarMargin)}, but schedule reports ${fmtPct(ebitdarMargin.value)}.`,
          refs: [ebitdar!.ref, totRev!.ref, ebitdarMargin.ref],
        });
      }

      // RT55-09 & RT55-08: Do NOT flip negative leaseLiab with Math.abs; also support explicit 7x/8x Aircraft Rent capitalization!
      if (!hasErr("TOTAL_DEBT", "AIRCRAFT_LEASE_LIAB", "ADJUSTED_DEBT") && totDebt && totDebt.value >= 0 && leaseLiab && leaseLiab.value >= 0 && adjDebt) {
        hasEbitdarFleet = true;
        const expAdjDebt = totDebt.value + leaseLiab.value;
        const ok = Math.abs(adjDebt.value - expAdjDebt) <= tolMoney(expAdjDebt, adjDebt.value);
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_ADJ_DEBT_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Lease-Adjusted Total Debt Proof (${period})` : `Lease-Adjusted Total Debt Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAdjDebt,
          actualValue: adjDebt.value,
          formattedExpected: fmtCurrency(expAdjDebt, sheetCurrency),
          formattedActual: fmtCurrency(adjDebt.value, sheetCurrency),
          detail: ok
            ? `Total Debt (${fmtCurrency(totDebt.value, sheetCurrency)}) + Aircraft Lease Liabilities (${fmtCurrency(leaseLiab.value, sheetCurrency)}) ties to Adjusted Debt (${fmtCurrency(adjDebt.value, sheetCurrency)}).`
            : `Expected Adjusted Debt ${fmtCurrency(expAdjDebt, sheetCurrency)}, but schedule reports ${fmtCurrency(adjDebt.value, sheetCurrency)}.`,
          refs: [totDebt.ref, leaseLiab.ref, adjDebt.ref],
        });
      } else if (!hasErr("TOTAL_DEBT", "AIRCRAFT_RENT", "ADJUSTED_DEBT") && totDebt && totDebt.value >= 0 && !leaseLiab && acRent && adjDebt?.capRentMultiple) {
        hasEbitdarFleet = true;
        const mult = adjDebt.capRentMultiple;
        const annRent = Math.abs(acRent.value) * (ebitdarIsAnn ? 1 : periodsPerYear);
        const expAdjDebt = totDebt.value + mult * annRent;
        const ok = Math.abs(adjDebt.value - expAdjDebt) <= tolMoney(expAdjDebt, adjDebt.value);
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_ADJ_DEBT_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Lease-Adjusted Total Debt (${mult}× Rent) Proof (${period})` : `Lease-Adjusted Total Debt (${mult}× Rent) Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: expAdjDebt,
          actualValue: adjDebt.value,
          formattedExpected: fmtCurrency(expAdjDebt, sheetCurrency),
          formattedActual: fmtCurrency(adjDebt.value, sheetCurrency),
          detail: ok
            ? `Total Debt (${fmtCurrency(totDebt.value, sheetCurrency)}) + ${mult}× Aircraft Rent (${fmtCurrency(mult * annRent, sheetCurrency)}) ties to Adjusted Debt (${fmtCurrency(adjDebt.value, sheetCurrency)}).`
            : `Expected Adjusted Debt (${mult}× Rent) ${fmtCurrency(expAdjDebt, sheetCurrency)}, but schedule reports ${fmtCurrency(adjDebt.value, sheetCurrency)}.`,
          refs: [totDebt.ref, acRent.ref, adjDebt.ref],
        });
      }

      // RT55-03: Annualize interim-period (Q1/H1/9M/month) flow EBITDAR when computing balance-sheet Debt / EBITDAR leverage!
      const annEbitdar = !hasErr("EBITDAR") && ebitdar ? (ebitdarIsAnn ? ebitdar.value : ebitdar.value * periodsPerYear) : undefined;
      const compAdjLev = !hasErr("ADJUSTED_DEBT") && adjDebt && annEbitdar !== undefined && annEbitdar > 1e-6 ? adjDebt.value / annEbitdar : undefined;
      if (!hasErr("ADJ_DEBT_EBITDAR") && adjLev && compAdjLev !== undefined) {
        hasEbitdarFleet = true;
        const ok = Math.abs(adjLev.value - compAdjLev) <= tolMult;
        const annTag = !ebitdarIsAnn && periodsPerYear > 1 ? `Annualized ` : "";
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_ADJ_LEVERAGE_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Adjusted Debt / EBITDAR Leverage Proof (${period})` : `Adjusted Debt / EBITDAR Leverage Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compAdjLev,
          actualValue: adjLev.value,
          formattedExpected: fmtMult(compAdjLev),
          formattedActual: fmtMult(adjLev.value),
          detail: ok
            ? `Adjusted Debt (${fmtCurrency(adjDebt!.value, sheetCurrency)}) ÷ ${annTag}EBITDAR (${fmtCurrency(annEbitdar!, sheetCurrency)}) ties to ${fmtMult(adjLev.value)}.`
            : `Expected Adjusted Debt / ${annTag}EBITDAR ${fmtMult(compAdjLev)}, but schedule reports ${fmtMult(adjLev.value)}.`,
          refs: [adjDebt!.ref, ebitdar!.ref, adjLev.ref],
        });
      }

      const compUtil =
        !hasErr("BLOCK_HOURS", "AVG_AIRCRAFT") && blockHrs && blockHrs.value >= 0 && avgAc && avgAc.value > 1e-6
          ? blockHrs.value / (avgAc.value * daysInPeriod)
          : undefined;
      if (!hasErr("DAILY_UTILIZATION") && dailyUtil && compUtil !== undefined) {
        hasEbitdarFleet = true;
        const ok = Math.abs(dailyUtil.value - compUtil) <= tolHrs;
        pushCheck({
          kind: "AIR_EBITDAR_FLEET_PROOF",
          accountKey: "AIR_UTILIZATION_PROOF",
          sheet: sheet.name,
          period,
          title: ok ? `Daily Aircraft Utilization Proof (${period})` : `Daily Aircraft Utilization Break (${period})`,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "GREEN" : "RED",
          expectedValue: compUtil,
          actualValue: dailyUtil.value,
          formattedExpected: fmtHours(compUtil),
          formattedActual: fmtHours(dailyUtil.value),
          detail: ok
            ? `Block Hours ÷ (${avgAc!.value.toFixed(0)} aircraft × ${daysInPeriod} calendar days) ties to ${fmtHours(dailyUtil.value)}.`
            : `Expected Daily Utilization ${fmtHours(compUtil)} (${daysInPeriod} days), but schedule reports ${fmtHours(dailyUtil.value)}.`,
          refs: [blockHrs!.ref, avgAc!.ref, dailyUtil.ref],
        });
      }

      // ── CHECK 4: 4 Independent Institutional Aviation / Transport Risk Watches (AMBER!) ──
      // 4A. Unit Margin Compression / Load Factor Watch (RT55-18: push ONLY refs contributing to the active breach!)
      const effLf = compLf ?? (!hasErr("LOAD_FACTOR") ? lf?.value : undefined);
      const unitBreaches: string[] = [];
      const watch4aRefs: AirlineCellRef[] = [];
      const push4a = (r?: AirlineCellRef) => {
        if (r && !watch4aRefs.some((x) => x.sheet === r.sheet && x.address === r.address)) watch4aRefs.push(r);
      };
      if (effRasm !== undefined && effCasm !== undefined && effCasm > effRasm + 1e-6) {
        unitBreaches.push(`${casmLbl} ${fmtUnitSubunit(effCasm, sheetCurrency)} > ${rasmLbl} ${fmtUnitSubunit(effRasm, sheetCurrency)}`);
        push4a(rasm?.ref);
        push4a(casm?.ref);
        push4a(totRev?.ref);
        push4a(totOpEx?.ref);
        push4a(asm?.ref);
      }
      if (effLf !== undefined && effLf < 0.75 - 1e-6) {
        unitBreaches.push(`Load Factor ${fmtPct(effLf)} < 75.00%`);
        push4a(lf?.ref);
        push4a(rpm?.ref);
        push4a(asm?.ref);
      }
      if (unitBreaches.length > 0) {
        hasUnitRev = true;
        pushCheck({
          kind: "AIR_OPERATIONAL_WATCH",
          accountKey: "AIR_UNIT_MARGIN_WATCH",
          sheet: sheet.name,
          period,
          title: `Airline Unit Margin / Load Factor Stress Watch (${unitBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: `${rasmLbl} >= ${casmLbl} · Load Factor >= 75%`,
          formattedActual: unitBreaches.join(" · "),
          detail: `Negative unit operating spread (${casmLbl} > ${rasmLbl}) or sub-75% passenger load factor signals unprofitable route capacity.`,
          refs: watch4aRefs,
        });
      }

      // 4B. Fuel Share Concentration Watch (Fuel / Total OpEx > 35%)
      const fuelShare =
        !hasErr("FUEL_EXPENSE", "TOTAL_OPEX") && fuelExp && totOpEx && Math.abs(totOpEx.value) > 1e-6
          ? Math.abs(fuelExp.value) / Math.abs(totOpEx.value)
          : undefined;
      if (fuelShare !== undefined && fuelShare > 0.35 + 1e-6) {
        hasUnitCostFuel = true;
        pushCheck({
          kind: "AIR_OPERATIONAL_WATCH",
          accountKey: "AIR_FUEL_SHARE_WATCH",
          sheet: sheet.name,
          period,
          title: `Jet Fuel Concentration Watch (Fuel ${fmtPct(fuelShare)} of OpEx > 35%) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "Fuel / OpEx <= 35.00%",
          formattedActual: fmtPct(fuelShare),
          detail: `Aircraft fuel accounts for ${fmtPct(fuelShare)} of total operating expenses — high unhedged jet-fuel crack spread exposure.`,
          refs: [fuelExp!.ref, totOpEx!.ref, fuelPrice?.ref].filter((x): x is AirlineCellRef => Boolean(x)),
        });
      }

      // 4C. EBITDAR Leverage / Distress Watch (RT55-18: push ONLY refs contributing to the active breach!)
      const effAdjLev = compAdjLev ?? (!hasErr("ADJ_DEBT_EBITDAR") ? adjLev?.value : undefined);
      const levBreaches: string[] = [];
      const watch4cRefs: AirlineCellRef[] = [];
      const push4c = (r?: AirlineCellRef) => {
        if (r && !watch4cRefs.some((x) => x.sheet === r.sheet && x.address === r.address)) watch4cRefs.push(r);
      };
      if (!hasErr("EBITDAR") && ebitdar && ebitdar.value <= 0) {
        levBreaches.push(`Non-positive EBITDAR (${fmtCurrency(ebitdar.value, sheetCurrency)})`);
        push4c(ebitdar.ref);
      } else if (effAdjLev !== undefined && effAdjLev > 5.0 + 1e-6) {
        levBreaches.push(`Adj Debt / EBITDAR ${fmtMult(effAdjLev)} > 5.00x`);
        push4c(adjLev?.ref);
        push4c(adjDebt?.ref);
        push4c(ebitdar?.ref);
        push4c(totDebt?.ref);
        push4c(leaseLiab?.ref);
      }
      if (levBreaches.length > 0) {
        hasEbitdarFleet = true;
        pushCheck({
          kind: "AIR_OPERATIONAL_WATCH",
          accountKey: "AIR_EBITDAR_LEVERAGE_WATCH",
          sheet: sheet.name,
          period,
          title: `Airline EBITDAR Leverage / Distress Watch (${levBreaches.join(" · ")}) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: "EBITDAR > 0 · Adj Debt / EBITDAR <= 5.00x",
          formattedActual: levBreaches.join(" · "),
          detail: `Lease-adjusted leverage exceeds 5.0x EBITDAR or EBITDAR is non-positive — heightened aircraft lessor / EETC refinancing risk.`,
          refs: watch4cRefs,
        });
      }

      // 4D. Fleet Utilization Watch (Daily Utilization < 7.0 hrs/day)
      const effUtil = compUtil ?? (!hasErr("DAILY_UTILIZATION") ? dailyUtil?.value : undefined);
      if (effUtil !== undefined && effUtil < 7.0 - 1e-6) {
        hasEbitdarFleet = true;
        pushCheck({
          kind: "AIR_OPERATIONAL_WATCH",
          accountKey: "AIR_UTILIZATION_WATCH",
          sheet: sheet.name,
          period,
          title: `Low Fleet Utilization Watch (${fmtHours(effUtil)} < 7.00 hrs/day) (${period})`,
          status: "WARNING",
          severity: "AMBER",
          formattedExpected: ">= 7.00 hrs/day",
          formattedActual: fmtHours(effUtil),
          detail: `Daily aircraft block-hour utilization (${fmtHours(effUtil)}) is below 7.0 hrs/day — indicates grounded aircraft, crew constraints, or under-utilized fleet.`,
          refs: [dailyUtil?.ref, blockHrs?.ref, avgAc?.ref].filter((x): x is AirlineCellRef => Boolean(x)),
        });
      }
    }
  }

  if (!anySheetMatched || checks.length === 0) {
    return emptyReport(sourceName, primaryCurrency ?? wbCurrency, warnings);
  }

  if (seenCurrencies.size > 1) {
    warnings.push(`Multiple currencies detected across airline/fleet schedules (${Array.from(seenCurrencies).join(", ")}) — each sheet audited natively.`);
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: AirlineAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const standardLabel =
    hasAnyIata && !hasAnyUs
      ? "IATA / IFRS 16"
      : hasAnyIata && hasAnyUs
        ? "DOT Form 41 & IATA"
        : "DOT Form 41 / US GAAP";

  const primarySched = primarySheetName ? schedule.filter((s) => s.sheet === primarySheetName) : schedule;
  const pickLatest = <T,>(getter: (s: AirlinePeriodSchedule) => T | undefined): { item: AirlinePeriodSchedule; val: T } | undefined => {
    const scan = (rows: AirlinePeriodSchedule[]) => {
      const candidates = rows
        .map((s, idx) => ({ s, idx, val: getter(s), parsed: parseAirPeriodOrder(s.period) }))
        .filter((x): x is { s: AirlinePeriodSchedule; idx: number; val: T; parsed: ReturnType<typeof parseAirPeriodOrder> } => x.val !== undefined);
      if (candidates.length === 0) return undefined;
      candidates.sort((a, b) => {
        const ka = a.parsed?.endSortKey ?? -1;
        const kb = b.parsed?.endSortKey ?? -1;
        if (ka !== kb) return kb - ka;
        return b.idx - a.idx;
      });
      return { item: candidates[0]!.s, val: candidates[0]!.val };
    };
    return scan(primarySched) ?? scan(schedule);
  };

  const latestLf = pickLatest((s) =>
    s.loadFactor !== undefined ? s.loadFactor : s.rpm !== undefined && s.asm !== undefined && s.asm > 1e-6 ? s.rpm / s.asm : undefined,
  );
  const latestRasm = pickLatest((s) =>
    s.rasmCents !== undefined
      ? s.rasmCents
      : s.totalRevenue !== undefined && s.asm !== undefined && s.asm > 1e-6
        ? (s.totalRevenue / s.asm) * unitSubunitFactor(s.currency)
        : undefined,
  );
  const latestPrasm = pickLatest((s) =>
    s.prasmCents !== undefined
      ? s.prasmCents
      : s.passengerRevenue !== undefined && s.asm !== undefined && s.asm > 1e-6
        ? (s.passengerRevenue / s.asm) * unitSubunitFactor(s.currency)
        : undefined,
  );
  const latestCasm = pickLatest((s) =>
    s.casmCents !== undefined
      ? s.casmCents
      : s.totalOpEx !== undefined && s.asm !== undefined && s.asm > 1e-6
        ? (Math.abs(s.totalOpEx) / s.asm) * unitSubunitFactor(s.currency)
        : undefined,
  );
  const latestCasmEx = pickLatest((s) =>
    s.casmExFuelCents !== undefined
      ? s.casmExFuelCents
      : s.totalOpEx !== undefined && s.fuelExpense !== undefined && s.asm !== undefined && s.asm > 1e-6
        ? ((Math.abs(s.totalOpEx) - Math.abs(s.fuelExpense)) / s.asm) * unitSubunitFactor(s.currency)
        : undefined,
  );
  const latestYield = pickLatest((s) =>
    s.passengerYieldCents !== undefined
      ? s.passengerYieldCents
      : s.passengerRevenue !== undefined && s.rpm !== undefined && s.rpm > 1e-6
        ? (s.passengerRevenue / s.rpm) * unitSubunitFactor(s.currency)
        : undefined,
  );
  // RT55-14: Compute Unit Spread ONLY when RASM & CASM come from the EXACT same sheet & period!
  const latestUnitSpread = pickLatest((s) => {
    if (s.unitSpreadCents !== undefined) return s.unitSpreadCents;
    const r =
      s.rasmCents !== undefined
        ? s.rasmCents
        : s.totalRevenue !== undefined && s.asm !== undefined && s.asm > 1e-6
          ? (s.totalRevenue / s.asm) * unitSubunitFactor(s.currency)
          : undefined;
    const c =
      s.casmCents !== undefined
        ? s.casmCents
        : s.totalOpEx !== undefined && s.asm !== undefined && s.asm > 1e-6
          ? (Math.abs(s.totalOpEx) / s.asm) * unitSubunitFactor(s.currency)
          : undefined;
    return r !== undefined && c !== undefined ? r - c : undefined;
  });
  const latestEbitdar = pickLatest((s) => s.ebitdar);
  const latestEbitdarMargin = pickLatest((s) =>
    s.ebitdarMargin !== undefined ? s.ebitdarMargin : s.ebitdar !== undefined && s.totalRevenue !== undefined && s.totalRevenue > 1e-6 ? s.ebitdar / s.totalRevenue : undefined,
  );
  // RT55-03: Annualize interim EBITDAR in fallback latestAdjDebtToEbitdar!
  const latestAdjLev = pickLatest((s) => {
    if (s.adjustedDebtToEbitdar !== undefined) return s.adjustedDebtToEbitdar;
    if (s.adjustedDebt !== undefined && s.ebitdar !== undefined) {
      const ann = s.ebitdarIsAnnualized ? s.ebitdar : s.ebitdar * s.periodsPerYear;
      if (ann > 1e-6) return s.adjustedDebt / ann;
    }
    return undefined;
  });
  const latestUtil = pickLatest((s) =>
    s.dailyUtilizationHrs !== undefined
      ? s.dailyUtilizationHrs
      : s.blockHours !== undefined && s.avgAircraft !== undefined && s.avgAircraft > 1e-6
        ? s.blockHours / (s.avgAircraft * s.daysInPeriod)
        : undefined,
  );

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    currency: primaryCurrency ?? wbCurrency,
    overallStatus,
    metrics: {
      standardLabel,
      capacityUnit: primaryCapUnit,
      periodCount: schedule.length,
      hasUnitRev,
      hasUnitCostFuel,
      hasEbitdarFleet,
      latestLoadFactor: latestLf?.val,
      latestRasmCents: latestRasm?.val,
      latestRasmCurrency: latestRasm?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestRasmCapUnit: latestRasm?.item.capacityUnit ?? primaryCapUnit,
      latestRasmSheet: latestRasm?.item.sheet,
      latestRasmPeriod: latestRasm?.item.period,
      latestPrasmCents: latestPrasm?.val,
      latestCasmCents: latestCasm?.val,
      latestCasmCurrency: latestCasm?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestCasmCapUnit: latestCasm?.item.capacityUnit ?? primaryCapUnit,
      latestCasmSheet: latestCasm?.item.sheet,
      latestCasmPeriod: latestCasm?.item.period,
      latestCasmExFuelCents: latestCasmEx?.val,
      latestYieldCents: latestYield?.val,
      latestUnitSpreadCents: latestUnitSpread?.val,
      latestUnitSpreadCurrency: latestUnitSpread?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEbitdar: latestEbitdar?.val,
      latestEbitdarCurrency: latestEbitdar?.item.currency ?? primaryCurrency ?? wbCurrency,
      latestEbitdarMargin: latestEbitdarMargin?.val,
      latestAdjDebtToEbitdar: latestAdjLev?.val,
      latestUtilizationHrs: latestUtil?.val,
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
    .replace(/[\r\n]+/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, " ")
    .replace(/\|/g, "\\|");
}

export function buildAirlineFleetAuditMemoMarkdown(
  report: AirlineAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  const ebitdarCcy = report.metrics.latestEbitdarCurrency ?? report.currency;
  const rasmCcy = report.metrics.latestRasmCurrency ?? report.currency;
  const casmCcy = report.metrics.latestCasmCurrency ?? report.currency;
  const rasmLbl = (report.metrics.latestRasmCapUnit ?? report.metrics.capacityUnit) === "ASK" ? "RASK" : "RASM";
  const casmLbl = (report.metrics.latestCasmCapUnit ?? report.metrics.capacityUnit) === "ASK" ? "CASK" : "CASM";
  lines.push("# Crossfoot Aviation, Shipping & Fleet Economics Audit Memo");
  lines.push("");
  lines.push(`- **Carrier / Operator:** ${mdCell(engagement?.clientName || report.sourceName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Preparer:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Standard:** ${report.metrics.standardLabel} (${report.metrics.capacityUnit})`);
  lines.push(`- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`);
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}`);
  if (
    report.metrics.latestLoadFactor !== undefined ||
    report.metrics.latestRasmCents !== undefined ||
    report.metrics.latestCasmCents !== undefined ||
    report.metrics.latestCasmExFuelCents !== undefined
  ) {
    const unitParts: string[] = [];
    if (report.metrics.latestLoadFactor !== undefined) unitParts.push(`Load Factor ${fmtPct(report.metrics.latestLoadFactor)}`);
    if (report.metrics.latestRasmCents !== undefined) unitParts.push(`${rasmLbl} ${fmtUnitSubunit(report.metrics.latestRasmCents, rasmCcy)}`);
    if (report.metrics.latestCasmCents !== undefined) unitParts.push(`${casmLbl} ${fmtUnitSubunit(report.metrics.latestCasmCents, casmCcy)}`);
    if (report.metrics.latestCasmExFuelCents !== undefined) unitParts.push(`${casmLbl}-ex Fuel ${fmtUnitSubunit(report.metrics.latestCasmExFuelCents, casmCcy)}`);
    lines.push(`- **Unit Economics:** ${unitParts.join(" · ")}`);
  }
  if (
    report.metrics.latestEbitdar !== undefined ||
    report.metrics.latestEbitdarMargin !== undefined ||
    report.metrics.latestAdjDebtToEbitdar !== undefined ||
    report.metrics.latestUtilizationHrs !== undefined
  ) {
    const fleetParts: string[] = [];
    if (report.metrics.latestEbitdar !== undefined) fleetParts.push(`EBITDAR ${fmtCurrency(report.metrics.latestEbitdar, ebitdarCcy)}`);
    if (report.metrics.latestEbitdarMargin !== undefined) fleetParts.push(`Margin ${fmtPct(report.metrics.latestEbitdarMargin)}`);
    if (report.metrics.latestAdjDebtToEbitdar !== undefined) fleetParts.push(`Adj Debt/EBITDAR ${fmtMult(report.metrics.latestAdjDebtToEbitdar)}`);
    if (report.metrics.latestUtilizationHrs !== undefined) fleetParts.push(`Utilization ${fmtHours(report.metrics.latestUtilizationHrs)}`);
    lines.push(`- **EBITDAR & Fleet:** ${fleetParts.join(" · ")}`);
  }
  lines.push("");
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
    `_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic DOT Form 41 / IATA airline & fleet economics verifier)._`,
  );
  return lines.join("\n");
}
