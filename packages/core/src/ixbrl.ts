/**
 * Crossfoot v2.0.0 — Inline XBRL (iXBRL / SEC 10-Q/10-K & ESEF HTML) Fact Extractor,
 * Tag Integrity Auditor & Excel Tie-Out Bridge!
 *
 * Hardened against RT10-01, RT10-02, RT10-03, RT10-04, RT10-13, RT10-14, RT10-15, RT10-17:
 *  - RT10-03 & RT10-13: Single-pass linear-time XML/HTML state-machine tokenizer (ZERO ReDoS,
 *    O(N) incremental line numbers, strips `<!-- ... -->` / `<script>` / `<style>`, handles `>` inside
 *    quoted attribute values, custom namespace prefixes like `ixbrl:`/`i:`, nested `nonFraction` &
 *    `exclude`, and self-closing `<ix:nonFraction ... />`!).
 *  - RT10-02 & RT10-17: Exact BigInt string scaling (`digits * 10^(scale + 6 - fracLen)`) before
 *    micro-unit rounding, exact XBRL `decimals` -> `RoundingInterval` (`INF` -> closed point `[v, v]`,
 *    integer `d` -> `10^(6-d)` quantum), `preserveExactInterval: true` so `runCrossfootAudit` NEVER
 *    clobbers negative `scale` or `%` precision, single-pass XML entity decoder, exact UTC-day period
 *    classification, and explicit `ParsedFinancialNumber` construction (zero `{ ...null }`!).
 *  - RT10-04: Full EU ESEF `format` locale inference (`ixt:numcommadecimal`/`numcomma` -> `"EU"`),
 *    full `<xbrli:divide>` unit parsing, and `iso4217:([A-Z]{3})` -> `parsed.currency` mapping!
 *  - RT10-14 & RT10-15: Fires `IXBRL_SIGN_TAG_MISMATCH` unconditionally on inner/outer negative syntax
 *    over a 48-char stripped window, and keys `IXBRL_DUPLICATE_CONFLICT` by canonical unit measure
 *    using XBRL rounding-interval overlap!
 */

import { intervalForDisplayedValue } from "./decimal.ts";
import { sha256HexBytes } from "./share.ts";
import {
  DECIMAL_SCALE,
  type NumberLocale,
  type ParsedFinancialNumber,
  type PdfExtractedTable,
  type PdfExtractionResult,
  type PdfNumericCell,
  type PdfTableRow,
  type RoundingInterval,
  type RoundingMode,
} from "./types.ts";

const MAX_IXBRL_BYTES = 25 * 1024 * 1024; // 25 MB safety cap
const MAX_IXBRL_FACTS = 50_000;

export interface IxbrlContext {
  id: string;
  entityIdentifier?: string;
  instant?: string;
  startDate?: string;
  endDate?: string;
  isDimensional: boolean;
  dimensions: string[];
  periodLabel: string;
}

export interface IxbrlFact {
  id: string;
  name: string;
  localName: string;
  humanLabel: string;
  contextRef: string;
  unitRef?: string;
  canonicalUnit?: string;
  currency?: string;
  scale: number;
  decimals?: string;
  sign?: "-";
  format?: string;
  rawText: string;
  valueMicro: bigint;
  interval: RoundingInterval;
  isPercent: boolean;
  isDimensional: boolean;
  periodLabel: string;
  lineNumber: number;
}

export interface IxbrlTagFinding {
  id: string;
  kind: "IXBRL_DUPLICATE_CONFLICT" | "IXBRL_SIGN_TAG_MISMATCH" | "IXBRL_INVALID_CONTEXT" | "IXBRL_INVALID_SCALE";
  severity: "RED" | "AMBER";
  concept: string;
  contextRef: string;
  detail: string;
  lineNumber: number;
}

export interface IxbrlParseOptions {
  locale?: NumberLocale;
  roundingMode?: RoundingMode;
}

export interface IxbrlParseResult {
  fileName: string;
  sha256Hex: string;
  contexts: Map<string, IxbrlContext>;
  units: Map<string, string>;
  facts: IxbrlFact[];
  tagFindings: IxbrlTagFinding[];
  asDocumentModel: PdfExtractionResult;
}

const XBRL_CONCEPT_LABELS: Record<string, string> = {
  revenues: "Total Revenue",
  revenuefromcontractwithcustomerexcludingassessedtax: "Total Revenue",
  revenuefromcontractwithcustomerincludingassessedtax: "Total Revenue",
  salesrevenuenet: "Net Sales",
  costofrevenue: "Cost of Revenue",
  costofgoodsandservicessold: "Cost of Goods Sold",
  grossprofit: "Gross Profit",
  researchanddevelopmentexpense: "Research & Development",
  sellinggeneralandadministrativeexpense: "SG&A Expenses",
  operatingexpenses: "Total Operating Expenses",
  operatingincomeloss: "Operating Income",
  netincomeloss: "Net Income",
  profitloss: "Net Income",
  earningspersharebasic: "Basic EPS",
  earningspersharediluted: "Diluted EPS",
  cashandcashequivalentsatcarryingvalue: "Cash and Cash Equivalents",
  accountsreceivablenetcurrent: "Accounts Receivable",
  assetscurrent: "Total Current Assets",
  assets: "Total Assets",
  liabilitiescurrent: "Total Current Liabilities",
  liabilities: "Total Liabilities",
  longtermdebt: "Long-Term Debt",
  longtermdebtnoncurrent: "Long-Term Debt",
  stockholdersequity: "Total Stockholders' Equity",
  liabilitiesandstockholdersequity: "Total Liabilities and Stockholders' Equity",
  netcashprovidedbyusedinoperatingactivities: "Operating Cash Flow",
  netcashprovidedbyusedininvestingactivities: "Investing Cash Flow",
  netcashprovidedbyusedinfinancingactivities: "Financing Cash Flow",
  revenue: "Total Revenue",
  costofsales: "Cost of Sales",
  equity: "Total Equity",
};

/** RT10-17: Single-pass XML entity decoder (NEVER double-decodes `&amp;lt;` -> `<`!). */
function decodeXmlEntitiesSinglePass(s: string): string {
  return s.replace(/&(?:nbsp|#160|amp|lt|gt|quot|apos|#(\d+)|#x([0-9a-fA-F]+));/gi, (m, dec, hex) => {
    const low = m.toLowerCase();
    if (low === "&nbsp;" || low === "&#160;") return " ";
    if (low === "&amp;") return "&";
    if (low === "&lt;") return "<";
    if (low === "&gt;") return ">";
    if (low === "&quot;") return '"';
    if (low === "&apos;") return "'";
    const code = dec ? Number(dec) : hex ? parseInt(hex, 16) : -1;
    return Number.isInteger(code) && code >= 32 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
  });
}

function camelToHumanLabel(localName: string): string {
  const mapped = XBRL_CONCEPT_LABELS[localName.toLowerCase()];
  if (mapped) return mapped;
  return localName
    .replace(/([a-z0-9])([A-Z])/g, "$1 $2")
    .replace(/([A-Z]+)([A-Z][a-z])/g, "$1 $2")
    .trim();
}

/** RT10-17: Exact UTC-day duration classification (no stub-period mislabeling!). */
function formatXbrlPeriodLabel(instant?: string, startDate?: string, endDate?: string): string {
  const parseYmd = (s: string) => {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s.trim());
    return m ? { y: Number(m[1]), m: Number(m[2]), d: Number(m[3]) } : null;
  };
  if (instant) {
    const p = parseYmd(instant);
    if (!p) return instant;
    if (p.m === 12 && p.d >= 28) return `FY ${p.y}`;
    if (p.m === 3 && p.d >= 28) return `Q1 ${p.y}`;
    if (p.m === 6 && p.d >= 28) return `Q2 ${p.y}`;
    if (p.m === 9 && p.d >= 28) return `Q3 ${p.y}`;
    return instant;
  }
  if (startDate && endDate) {
    const ps = parseYmd(startDate);
    const pe = parseYmd(endDate);
    if (!ps || !pe) return `${startDate}..${endDate}`;
    const days =
      Math.round(
        (Date.UTC(pe.y, pe.m - 1, pe.d) - Date.UTC(ps.y, ps.m - 1, ps.d)) / 86_400_000,
      ) + 1;
    if (days >= 355 && days <= 375) return `FY ${pe.y}`;
    if (days >= 80 && days <= 100) {
      const q = Math.min(4, Math.max(1, Math.ceil(pe.m / 3)));
      return `Q${q} ${pe.y}`;
    }
    if (days >= 170 && days <= 195) return `H${pe.m <= 6 ? 1 : 2} ${pe.y}`;
    if (days >= 260 && days <= 285) return `9M ${pe.y}`;
    return `${startDate}..${endDate}`;
  }
  return "Current";
}

function pow10BigInt(exp: number): bigint {
  if (exp <= 0) return 1n;
  return 10n ** BigInt(exp);
}

/**
 * RT10-02 & RT10-04: Exact BigInt decimal string parser with full XBRL `scale` applied BEFORE
 * rounding to micro-units (10^-6), supporting US & EU (`ixt:numcommadecimal`) formats!
 */
function parseIxbrlDecimalToMicro(
  rawText: string,
  scale: number,
  locale: "US" | "EU",
  isPercent: boolean,
): { valueMicro: bigint; displayedDecimals: number; negativeInText: boolean; normalizedDisplay: string } | null {
  let s = rawText.trim();
  if (!s) return null;
  let negativeInText = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    negativeInText = true;
    s = s.slice(1, -1).trim();
  }
  if (/^[-−]/.test(s)) {
    negativeInText = true;
    s = s.slice(1).trim();
  }
  s = s.replace(/[$€£¥%]/g, "").replace(/\u00a0/g, " ").trim();
  if (!s) return null;

  let clean: string;
  if (locale === "EU") {
    // EU: `.` or space is thousands separator, `,` is decimal separator
    if (/^\d{1,3}(?:[.\s]\d{3})+(?:,\d+)?$/.test(s)) {
      clean = s.replace(/[.\s]/g, "").replace(",", ".");
    } else if (/^\d+(?:,\d+)?$/.test(s)) {
      clean = s.replace(",", ".");
    } else if (/^\d{1,3}(?:,\d{3})+(?:\.\d+)?$/.test(s)) {
      // Fallback if US formatted despite EU hint
      clean = s.replace(/,/g, "");
    } else {
      return null;
    }
  } else {
    if (/^\d{1,3}(?:[,\s]\d{3})+(?:\.\d+)?$/.test(s)) {
      clean = s.replace(/[,\s]/g, "");
    } else if (/^\d+(?:\.\d+)?$/.test(s)) {
      clean = s;
    } else {
      return null;
    }
  }

  const dotIdx = clean.indexOf(".");
  const intDigits = dotIdx === -1 ? clean : clean.slice(0, dotIdx);
  const fracDigits = dotIdx === -1 ? "" : clean.slice(dotIdx + 1);
  if (!/^\d+$/.test(intDigits) || (fracDigits && !/^\d+$/.test(fracDigits))) return null;

  const displayedDecimals = fracDigits.length;
  const allDigits = BigInt(intDigits + fracDigits);
  // For percentage facts (`isPercent`), Crossfoot stores percentage points (`72.5%` -> `72.5 * 10^6`).
  // XBRL expresses `72.5%` as raw `"72.5"` with `scale="-2"`, so effective scale for percentage points is `scale + 2`!
  const effectiveScale = isPercent ? scale + 2 : scale;
  const shift = effectiveScale + 6 - displayedDecimals;

  let magMicro: bigint;
  if (shift >= 0) {
    magMicro = allDigits * pow10BigInt(shift);
  } else {
    const div = pow10BigInt(-shift);
    const half = div / 2n;
    magMicro = (allDigits + half) / div; // Half-away-from-zero rounding to micro-units
  }

  return {
    valueMicro: negativeInText ? -magMicro : magMicro,
    displayedDecimals,
    negativeInText,
    normalizedDisplay: clean,
  };
}

/** RT10-02: Compute exact XBRL RoundingInterval from `decimals` attribute (`INF` -> point, integer `d` -> `10^(6-d)`). */
function computeIxbrlInterval(
  valueMicro: bigint,
  decimalsAttr: string | undefined,
  scale: number,
  displayedDecimals: number,
  isPercent: boolean,
  roundingMode: RoundingMode,
): { unitStepMicro: bigint; interval: RoundingInterval } {
  const decTrim = decimalsAttr?.trim().toUpperCase();
  if (decTrim === "INF") {
    return {
      unitStepMicro: 0n,
      interval: { lo: valueMicro, hi: valueMicro, loInclusive: true, hiInclusive: true },
    };
  }
  if (decTrim && /^-?\d+$/.test(decTrim)) {
    const d = Math.max(-15, Math.min(15, Number(decTrim)));
    // For percentages stored in percentage points (`100x` ratio), `decimals="4"` on ratio `0.7254` means `0.01%` = `d - 2` decimals in pp!
    const effDec = isPercent ? d - 2 : d;
    const stepExp = 6 - effDec;
    if (stepExp <= 0) {
      return {
        unitStepMicro: 0n,
        interval: { lo: valueMicro, hi: valueMicro, loInclusive: true, hiInclusive: true },
      };
    }
    const unitStepMicro = pow10BigInt(stepExp);
    return {
      unitStepMicro,
      interval: intervalForDisplayedValue(valueMicro, unitStepMicro, roundingMode),
    };
  }
  // Fallback when `decimals` attribute is omitted: infer from displayed precision + effectiveScale
  const effScale = isPercent ? scale + 2 : scale;
  const stepExp = effScale + 6 - displayedDecimals;
  if (stepExp <= 0) {
    return {
      unitStepMicro: 0n,
      interval: { lo: valueMicro, hi: valueMicro, loInclusive: true, hiInclusive: true },
    };
  }
  const unitStepMicro = pow10BigInt(stepExp);
  return {
    unitStepMicro,
    interval: intervalForDisplayedValue(valueMicro, unitStepMicro, roundingMode),
  };
}

function intervalsOverlap(a: RoundingInterval, b: RoundingInterval): boolean {
  if (a.hi < b.lo || b.hi < a.lo) return false;
  if (a.hi === b.lo && (!a.hiInclusive || !b.loInclusive)) return false;
  if (b.hi === a.lo && (!b.hiInclusive || !a.loInclusive)) return false;
  return true;
}

function formatMicroDecimalString(valueMicro: bigint, decimals: number): string {
  const neg = valueMicro < 0n;
  const abs = neg ? -valueMicro : valueMicro;
  const intPart = abs / DECIMAL_SCALE;
  const fracMicro = (abs % DECIMAL_SCALE).toString().padStart(6, "0");
  const d = Math.max(0, Math.min(6, decimals));
  const body = d === 0 ? intPart.toString() : `${intPart.toString()}.${fracMicro.slice(0, d)}`;
  return neg ? `-${body}` : body;
}

/** Linear-time attribute parser on a single opening tag's raw attribute slice (already quote-delimited!). */
function parseAttrsLinear(src: string, start: number, end: number): Record<string, string> {
  const attrs: Record<string, string> = {};
  let i = start;
  while (i < end) {
    while (i < end && (src.charCodeAt(i) <= 32 || src[i] === "/")) i++;
    if (i >= end) break;
    const nameStart = i;
    while (i < end && src.charCodeAt(i) > 32 && src[i] !== "=" && src[i] !== "/") i++;
    const name = src.slice(nameStart, i).toLowerCase();
    while (i < end && src.charCodeAt(i) <= 32) i++;
    if (i < end && src[i] === "=") {
      i++;
      while (i < end && src.charCodeAt(i) <= 32) i++;
      if (i < end && (src[i] === '"' || src[i] === "'")) {
        const q = src[i]!;
        i++;
        const vStart = i;
        while (i < end && src[i] !== q) i++;
        attrs[name] = decodeXmlEntitiesSinglePass(src.slice(vStart, i));
        if (i < end) i++;
      } else {
        const vStart = i;
        while (i < end && src.charCodeAt(i) > 32 && src[i] !== ">") i++;
        attrs[name] = decodeXmlEntitiesSinglePass(src.slice(vStart, i));
      }
    } else if (name) {
      attrs[name] = "";
    }
  }
  return attrs;
}

interface ParsedTagToken {
  kind: "open" | "close" | "selfclose";
  rawName: string;
  prefix: string;
  localName: string; // lowercased
  attrs: Record<string, string>;
  tagStart: number;
  tagEnd: number;
  lineNumber: number;
}

/**
 * RT10-03 & RT10-13: Single-pass O(N) XML/HTML state-machine scanner!
 * Skips comments `<!-- ... -->`, `<![CDATA[...]]>`, `<script>...</script>`, `<style>...</style>`,
 * respects quoted `>` inside attributes, and tracks line numbers in O(N) total!
 */
function tokenizeMarkupLinear(
  src: string,
  onTag: (tok: ParsedTagToken) => void,
  onText: (text: string, startIdx: number) => void,
): void {
  const len = src.length;
  let i = 0;
  let line = 1;
  let textStart = 0;

  const advanceTo = (target: number) => {
    for (let k = i; k < target && k < len; k++) {
      if (src.charCodeAt(k) === 10) line++;
    }
    i = target;
  };

  while (i < len) {
    const lt = src.indexOf("<", i);
    if (lt === -1) {
      if (textStart < len) onText(src.slice(textStart), textStart);
      break;
    }
    if (lt > textStart) {
      onText(src.slice(textStart, lt), textStart);
    }
    advanceTo(lt);
    const tagLine = line;

    // Comment `<!-- ... -->`
    if (src.startsWith("<!--", i)) {
      const endC = src.indexOf("-->", i + 4);
      const next = endC === -1 ? len : endC + 3;
      advanceTo(next);
      textStart = i;
      continue;
    }
    // CDATA `<![CDATA[ ... ]]>`
    if (src.startsWith("<![CDATA[", i)) {
      const endCd = src.indexOf("]]>", i + 9);
      const innerEnd = endCd === -1 ? len : endCd;
      onText(src.slice(i + 9, innerEnd), i + 9);
      advanceTo(endCd === -1 ? len : endCd + 3);
      textStart = i;
      continue;
    }
    // DOCTYPE / Processing instruction `<!...>` or `<?...?>`
    if (src[i + 1] === "!" || src[i + 1] === "?") {
      const gt = src.indexOf(">", i + 2);
      advanceTo(gt === -1 ? len : gt + 1);
      textStart = i;
      continue;
    }

    // Scan tag end respecting single/double quoted attribute values!
    let j = i + 1;
    let inQuote: string | null = null;
    while (j < len) {
      const ch = src[j]!;
      if (inQuote) {
        if (ch === inQuote) inQuote = null;
      } else if (ch === '"' || ch === "'") {
        inQuote = ch;
      } else if (ch === ">") {
        break;
      }
      j++;
    }
    if (j >= len) {
      // Unterminated tag
      break;
    }

    const tagEnd = j + 1;
    const isClose = src[i + 1] === "/";
    const nameStart = isClose ? i + 2 : i + 1;
    let nameEnd = nameStart;
    while (nameEnd < j && src.charCodeAt(nameEnd) > 32 && src[nameEnd] !== "/") nameEnd++;
    const rawName = src.slice(nameStart, nameEnd);
    const colonIdx = rawName.indexOf(":");
    const prefix = colonIdx === -1 ? "" : rawName.slice(0, colonIdx).toLowerCase();
    const localName = (colonIdx === -1 ? rawName : rawName.slice(colonIdx + 1)).toLowerCase();

    // Check self-closing `/>` (ignoring trailing whitespace before `>`)
    let k = j - 1;
    while (k >= nameEnd && src.charCodeAt(k) <= 32) k--;
    const isSelfClose = !isClose && k >= nameEnd && src[k] === "/";
    const attrEnd = isSelfClose ? k : j;

    const attrs = isClose ? {} : parseAttrsLinear(src, nameEnd, attrEnd);
    onTag({
      kind: isClose ? "close" : isSelfClose ? "selfclose" : "open",
      rawName,
      prefix,
      localName,
      attrs,
      tagStart: i,
      tagEnd,
      lineNumber: tagLine,
    });

    advanceTo(tagEnd);
    textStart = i;

    // Skip `<script>...</script>` and `<style>...</style>` raw blocks
    if (!isClose && !isSelfClose && (localName === "script" || localName === "style")) {
      const closeNeedle = `</${localName}`;
      const lowerRest = src.slice(i).toLowerCase();
      const closeRel = lowerRest.indexOf(closeNeedle);
      if (closeRel !== -1) {
        const gtClose = src.indexOf(">", i + closeRel);
        advanceTo(gtClose === -1 ? len : gtClose + 1);
        textStart = i;
      } else {
        advanceTo(len);
        textStart = i;
      }
    }
  }
}

function isNilAttr(attrs: Record<string, string>, xsiPrefixes: Set<string>): boolean {
  for (const [k, v] of Object.entries(attrs)) {
    if (v.trim().toLowerCase() !== "true") continue;
    const ci = k.indexOf(":");
    if (ci !== -1 && k.slice(ci + 1) === "nil") {
      const pfx = k.slice(0, ci);
      if (pfx === "xsi" || xsiPrefixes.has(pfx)) return true;
    }
  }
  return false;
}

function inferLocaleFromFormat(formatAttr: string | undefined, fallback: NumberLocale): "US" | "EU" {
  const low = (formatAttr ?? "").toLowerCase();
  if (/numcomma|commadecimal|spacecomma|num-comma/.test(low)) return "EU";
  if (/numdot|dotdecimal|spacedot|num-dot/.test(low)) return "US";
  return fallback === "EU" ? "EU" : "US";
}

function extractIsoCurrencyFromUnit(canonicalUnit: string | undefined): string | undefined {
  if (!canonicalUnit || canonicalUnit.includes("/")) return undefined;
  const m = /(?:^|:)([A-Z]{3})$/.exec(canonicalUnit.trim());
  if (!m) return undefined;
  const code = m[1]!;
  if (code === "USD" || code === "EUR" || code === "GBP" || code === "JPY" || code === "CAD" || code === "CHF" || code === "AUD") {
    return code;
  }
  return undefined;
}

/**
 * Parse an Inline XBRL (`.htm` / `.xhtml` / `.html`) SEC or ESEF filing into structured facts,
 * XBRL tag-integrity findings, and a canonical `PdfExtractionResult` for full Crossfoot tie-out!
 */
export async function parseInlineXbrlBytes(
  bytes: Uint8Array,
  fileName: string,
  options?: IxbrlParseOptions,
): Promise<IxbrlParseResult> {
  if (bytes.byteLength > MAX_IXBRL_BYTES) {
    throw new Error(`iXBRL file exceeds 25 MB safety limit (${(bytes.byteLength / 1048576).toFixed(1)} MB).`);
  }
  const sha256Hex = await sha256HexBytes(bytes);
  const html = new TextDecoder("utf-8").decode(bytes);
  const optLocale = options?.locale ?? "AUTO";
  const roundingMode = options?.roundingMode ?? "half-away-from-zero";

  const ixPrefixes = new Set<string>(["ix"]);
  const xsiPrefixes = new Set<string>(["xsi"]);

  const contexts = new Map<string, IxbrlContext>();
  const units = new Map<string, string>();
  const facts: IxbrlFact[] = [];
  const tagFindings: IxbrlTagFinding[] = [];
  const seenKeyValues = new Map<string, { valueMicro: bigint; interval: RoundingInterval; rawText: string; lineNumber: number }>();

  // State machine for `<context>` & `<unit>`
  let curCtx: {
    id: string;
    entityIdentifier?: string;
    instant?: string;
    startDate?: string;
    endDate?: string;
    dimensions: string[];
    hasTypedDim: boolean;
    activeField?: "identifier" | "instant" | "startdate" | "enddate" | "explicitmember";
    buf: string;
  } | null = null;

  let curUnit: {
    id: string;
    inNumerator: boolean;
    inDenominator: boolean;
    inMeasure: boolean;
    numMeasures: string[];
    denMeasures: string[];
    buf: string;
  } | null = null;

  // Stack for nested `<ix:nonFraction>` and `<ix:exclude>`!
  interface OpenNonFraction {
    attrs: Record<string, string>;
    tagStart: number;
    lineNumber: number;
    textParts: string[];
    skipSelf: boolean;
  }
  const nfStack: OpenNonFraction[] = [];
  let excludeDepth = 0;

  let factIdx = 0;
  let sawEuFormat = false;
  // Rolling visible text tail for wide HTML parenthetical sign detection (RT10-14)
  let recentPlainText = "";
  const pendingPostSignChecks: Array<{
    fact: IxbrlFact;
    hadOpenParenBefore: boolean;
    postWindowCharsRemaining: number;
    postBuf: string;
    alreadyFlagged: boolean;
  }> = [];

  const finalizeFact = (nf: OpenNonFraction, closeTagEnd: number) => {
    if (nf.skipSelf || factIdx >= MAX_IXBRL_FACTS) return;
    const attrs = nf.attrs;
    const name = attrs["name"]?.trim();
    const contextRef = attrs["contextref"]?.trim();
    if (!name || !contextRef) return;

    const rawText = decodeXmlEntitiesSinglePass(nf.textParts.join("")).replace(/\s+/g, " ").trim();
    if (!rawText) return;

    const ctxObj = contexts.get(contextRef);
    if (!ctxObj) {
      tagFindings.push({
        id: `IXBRL-CTX-${factIdx + 1}`,
        kind: "IXBRL_INVALID_CONTEXT",
        severity: "RED",
        concept: name,
        contextRef,
        detail: `Fact ${name} references undeclared contextRef '${contextRef}' (line ${nf.lineNumber}).`,
        lineNumber: nf.lineNumber,
      });
    }

    const scaleRaw = attrs["scale"]?.trim();
    let scale = 0;
    if (scaleRaw !== undefined && scaleRaw !== "") {
      if (!/^-?\d+$/.test(scaleRaw) || Math.abs(Number(scaleRaw)) > 12) {
        tagFindings.push({
          id: `IXBRL-SCALE-${factIdx + 1}`,
          kind: "IXBRL_INVALID_SCALE",
          severity: "RED",
          concept: name,
          contextRef,
          detail: `Fact ${name} has invalid/out-of-range scale='${scaleRaw}' (line ${nf.lineNumber}).`,
          lineNumber: nf.lineNumber,
        });
        return;
      }
      scale = Number(scaleRaw);
    }

    const signAttr = attrs["sign"]?.trim() === "-" ? "-" : undefined;
    const formatAttr = attrs["format"]?.trim();
    const decimalsAttr = attrs["decimals"]?.trim();
    const unitRef = attrs["unitref"]?.trim();
    const canonicalUnit = unitRef ? (units.get(unitRef) ?? unitRef) : undefined;
    const unitLower = (canonicalUnit ?? "").toLowerCase();
    const isPercent =
      rawText.includes("%") ||
      (scale === -2 && (unitLower.includes("pure") || unitRef?.toLowerCase().includes("pure") === true));
    const currency = extractIsoCurrencyFromUnit(canonicalUnit);

    const effectiveLocale = inferLocaleFromFormat(formatAttr, optLocale);
    if (effectiveLocale === "EU") sawEuFormat = true;

    const rawHasMinusOrParens = /^\(.*\)$/.test(rawText) || /^[-−]/.test(rawText);

    let valueMicro: bigint;
    let displayedDecimals = 0;
    if ((formatAttr && /zerodash/i.test(formatAttr)) || /^[-—–]$/.test(rawText)) {
      valueMicro = 0n;
    } else {
      const parsedDec = parseIxbrlDecimalToMicro(rawText, scale, effectiveLocale, isPercent);
      if (!parsedDec) return;
      displayedDecimals = parsedDec.displayedDecimals;
      const magMicro = parsedDec.valueMicro < 0n ? -parsedDec.valueMicro : parsedDec.valueMicro;
      const isNegative = signAttr === "-" || parsedDec.negativeInText;
      valueMicro = isNegative ? -magMicro : magMicro;
    }

    const { interval } = computeIxbrlInterval(
      valueMicro,
      decimalsAttr,
      scale,
      displayedDecimals,
      isPercent,
      roundingMode,
    );

    // RT10-14: Flag inner parenthetical/minus sign unconditionally (schema-invalid in iXBRL 1.1!)
    let signFlagged = false;
    if (rawHasMinusOrParens && signAttr !== "-") {
      signFlagged = true;
      tagFindings.push({
        id: `IXBRL-SIGN-${factIdx + 1}`,
        kind: "IXBRL_SIGN_TAG_MISMATCH",
        severity: "AMBER",
        concept: name,
        contextRef,
        detail: `Fact ${name} (${rawText}) contains negative sign/parentheses inside ix:nonFraction without sign="-" attribute (line ${nf.lineNumber}).`,
        lineNumber: nf.lineNumber,
      });
    }

    const localName = name.includes(":") ? name.slice(name.indexOf(":") + 1) : name;
    const humanLabel = camelToHumanLabel(localName);
    const periodLabel = ctxObj?.periodLabel ?? "Current";
    const isDimensional = ctxObj?.isDimensional ?? false;

    // RT10-15: Key duplicate check by canonical unit measure AND check XBRL rounding-interval overlap!
    const dupKey = `${name}|${contextRef}|${(canonicalUnit ?? "").toLowerCase()}`;
    const prev = seenKeyValues.get(dupKey);
    if (prev && !intervalsOverlap(prev.interval, interval)) {
      tagFindings.push({
        id: `IXBRL-DUP-${factIdx + 1}`,
        kind: "IXBRL_DUPLICATE_CONFLICT",
        severity: "RED",
        concept: name,
        contextRef,
        detail: `Duplicate iXBRL fact ${name} (${contextRef}) reports conflicting values outside rounding intervals: '${prev.rawText}' (line ${prev.lineNumber}) vs '${rawText}' (line ${nf.lineNumber}).`,
        lineNumber: nf.lineNumber,
      });
    } else if (!prev) {
      seenKeyValues.set(dupKey, { valueMicro, interval, rawText, lineNumber: nf.lineNumber });
    }

    const fact: IxbrlFact = {
      id: `IXF-${++factIdx}`,
      name,
      localName,
      humanLabel,
      contextRef,
      unitRef,
      canonicalUnit,
      currency,
      scale,
      decimals: decimalsAttr,
      sign: signAttr,
      format: formatAttr,
      rawText,
      valueMicro,
      interval,
      isPercent,
      isDimensional,
      periodLabel,
      lineNumber: nf.lineNumber,
    };
    facts.push(fact);

    // Check wide text-level parenthetical wrapper `(... <ix:nonFraction>100</ix:nonFraction> ...)` (RT10-14)
    if (!signFlagged && signAttr !== "-" && valueMicro > 0n) {
      const preText = recentPlainText.slice(-24);
      if (/\(\s*[$€£¥]?\s*$/.test(preText)) {
        // Also inspect immediate raw post-slice stripped of tags
        const rawPost = html.slice(closeTagEnd, Math.min(html.length, closeTagEnd + 48)).replace(/<[^>]+>/g, "");
        const decPost = decodeXmlEntitiesSinglePass(rawPost);
        if (/^\s*\)/.test(decPost)) {
          tagFindings.push({
            id: `IXBRL-SIGN-${factIdx}`,
            kind: "IXBRL_SIGN_TAG_MISMATCH",
            severity: "AMBER",
            concept: name,
            contextRef,
            detail: `Fact ${name} (${rawText}) is wrapped in display parentheses without sign="-" attribute (line ${nf.lineNumber}).`,
            lineNumber: nf.lineNumber,
          });
        } else {
          pendingPostSignChecks.push({
            fact,
            hadOpenParenBefore: true,
            postWindowCharsRemaining: 12,
            postBuf: "",
            alreadyFlagged: false,
          });
        }
      }
    }
  };

  tokenizeMarkupLinear(
    html,
    (tok) => {
      // Discover dynamic XML namespace bindings (RT10-03: supports ixbrl:, i:, default ns, custom xsi!)
      if (tok.kind !== "close") {
        for (const [k, v] of Object.entries(tok.attrs)) {
          const val = v.trim();
          if (k.startsWith("xmlns:")) {
            const pfx = k.slice(6);
            if (val.includes("inlineXBRL")) ixPrefixes.add(pfx);
            if (val.includes("XMLSchema-instance")) xsiPrefixes.add(pfx);
          } else if (k === "xmlns" && val.includes("inlineXBRL")) {
            ixPrefixes.add("");
          }
        }
      }

      const isIxTag = tok.prefix === "" ? ixPrefixes.has("") : ixPrefixes.has(tok.prefix);

      // Context parsing
      if (tok.localName === "context") {
        if (tok.kind === "open") {
          const id = tok.attrs["id"]?.trim();
          if (id) {
            curCtx = { id, dimensions: [], hasTypedDim: false, buf: "" };
          }
        } else if (tok.kind === "close" && curCtx) {
          contexts.set(curCtx.id, {
            id: curCtx.id,
            entityIdentifier: curCtx.entityIdentifier,
            instant: curCtx.instant,
            startDate: curCtx.startDate,
            endDate: curCtx.endDate,
            isDimensional: curCtx.dimensions.length > 0 || curCtx.hasTypedDim,
            dimensions: curCtx.dimensions,
            periodLabel: formatXbrlPeriodLabel(curCtx.instant, curCtx.startDate, curCtx.endDate),
          });
          curCtx = null;
        }
        return;
      }

      if (curCtx) {
        if (
          tok.localName === "identifier" ||
          tok.localName === "instant" ||
          tok.localName === "startdate" ||
          tok.localName === "enddate" ||
          tok.localName === "explicitmember"
        ) {
          if (tok.kind === "open") {
            curCtx.activeField = tok.localName;
            curCtx.buf = "";
          } else if (tok.kind === "close" && curCtx.activeField === tok.localName) {
            const val = decodeXmlEntitiesSinglePass(curCtx.buf).trim();
            if (val) {
              if (tok.localName === "identifier") curCtx.entityIdentifier = val;
              else if (tok.localName === "instant") curCtx.instant = val;
              else if (tok.localName === "startdate") curCtx.startDate = val;
              else if (tok.localName === "enddate") curCtx.endDate = val;
              else if (tok.localName === "explicitmember") curCtx.dimensions.push(val);
            }
            curCtx.activeField = undefined;
            curCtx.buf = "";
          }
        } else if (tok.localName === "typedmember" && tok.kind !== "close") {
          curCtx.hasTypedDim = true;
        }
        return;
      }

      // Unit parsing (RT10-04: handles `<xbrli:divide>` numerator / denominator!)
      if (tok.localName === "unit") {
        if (tok.kind === "open") {
          const id = tok.attrs["id"]?.trim();
          if (id) {
            curUnit = {
              id,
              inNumerator: false,
              inDenominator: false,
              inMeasure: false,
              numMeasures: [],
              denMeasures: [],
              buf: "",
            };
          }
        } else if (tok.kind === "close" && curUnit) {
          const numStr = curUnit.numMeasures.join("*");
          const denStr = curUnit.denMeasures.join("*");
          const canonical = denStr ? `${numStr}/${denStr}` : numStr;
          if (canonical) units.set(curUnit.id, canonical);
          curUnit = null;
        }
        return;
      }

      if (curUnit) {
        if (tok.localName === "unitnumerator") {
          curUnit.inNumerator = tok.kind === "open";
        } else if (tok.localName === "unitdenominator") {
          curUnit.inDenominator = tok.kind === "open";
        } else if (tok.localName === "measure") {
          if (tok.kind === "open") {
            curUnit.inMeasure = true;
            curUnit.buf = "";
          } else if (tok.kind === "close" && curUnit.inMeasure) {
            const mVal = decodeXmlEntitiesSinglePass(curUnit.buf).trim();
            if (mVal) {
              if (curUnit.inDenominator) curUnit.denMeasures.push(mVal);
              else curUnit.numMeasures.push(mVal);
            }
            curUnit.inMeasure = false;
            curUnit.buf = "";
          }
        }
        return;
      }

      // `<ix:exclude>` nesting
      if (isIxTag && tok.localName === "exclude") {
        if (tok.kind === "open") excludeDepth++;
        else if (tok.kind === "close" && excludeDepth > 0) excludeDepth--;
        return;
      }

      // `<ix:nonFraction>` (supports custom prefixes, self-closing, and nested tags!)
      if (isIxTag && tok.localName === "nonfraction") {
        if (tok.kind === "selfclose") {
          // Self-closing tag (e.g. xsi:nil="true" or empty) — never swallows subsequent facts!
          return;
        }
        if (tok.kind === "open") {
          nfStack.push({
            attrs: tok.attrs,
            tagStart: tok.tagStart,
            lineNumber: tok.lineNumber,
            textParts: [],
            skipSelf: isNilAttr(tok.attrs, xsiPrefixes),
          });
        } else if (tok.kind === "close" && nfStack.length > 0) {
          const popped = nfStack.pop()!;
          finalizeFact(popped, tok.tagEnd);
        }
      }
    },
    (text) => {
      if (curCtx?.activeField) {
        curCtx.buf += text;
        return;
      }
      if (curUnit?.inMeasure) {
        curUnit.buf += text;
        return;
      }
      if (nfStack.length > 0) {
        if (excludeDepth === 0) {
          // Append text to ALL open nonFraction frames so nested tags preserve full outer text!
          for (const frame of nfStack) {
            frame.textParts.push(text);
          }
        }
        return;
      }
      const decoded = decodeXmlEntitiesSinglePass(text);
      if (decoded.trim()) {
        recentPlainText = (recentPlainText + decoded).slice(-48);
        for (const p of pendingPostSignChecks) {
          if (p.alreadyFlagged || p.postWindowCharsRemaining <= 0) continue;
          p.postBuf += decoded;
          p.postWindowCharsRemaining -= decoded.length;
          if (/^\s*\)/.test(p.postBuf)) {
            p.alreadyFlagged = true;
            tagFindings.push({
              id: `IXBRL-SIGN-${p.fact.id}`,
              kind: "IXBRL_SIGN_TAG_MISMATCH",
              severity: "AMBER",
              concept: p.fact.name,
              contextRef: p.fact.contextRef,
              detail: `Fact ${p.fact.name} (${p.fact.rawText}) is wrapped in display parentheses without sign="-" attribute (line ${p.fact.lineNumber}).`,
              lineNumber: p.fact.lineNumber,
            });
          }
        }
      }
    },
  );

  // Project non-dimensional (consolidated) facts into canonical `PdfExtractionResult`!
  const consolidatedFacts = facts.filter((f) => !f.isDimensional);
  const periods = [...new Set(consolidatedFacts.map((f) => f.periodLabel))];
  const byLabel = new Map<string, Map<string, IxbrlFact>>();
  for (const f of consolidatedFacts) {
    let pm = byLabel.get(f.humanLabel);
    if (!pm) {
      pm = new Map();
      byLabel.set(f.humanLabel, pm);
    }
    if (!pm.has(f.periodLabel)) pm.set(f.periodLabel, f);
  }

  const rows: PdfTableRow[] = [];
  const allCells: PdfNumericCell[] = [];
  let rowIdx = 0;

  for (const [label, periodMap] of byLabel.entries()) {
    const rowCells: PdfNumericCell[] = [];
    for (let colIdx = 0; colIdx < periods.length; colIdx++) {
      const period = periods[colIdx]!;
      const f = periodMap.get(period);
      if (!f) continue;

      const scaleMult = f.isPercent || f.scale <= 0 ? 1n : pow10BigInt(f.scale);
      const rawFracLen = f.rawText.includes(".")
        ? f.rawText.split(".")[1]!.replace(/\D/g, "").length
        : f.rawText.includes(",") && sawEuFormat
          ? f.rawText.split(",")[1]!.replace(/\D/g, "").length
          : 0;
      const displayStr = f.isPercent
        ? `${formatMicroDecimalString(f.valueMicro, Math.max(1, rawFracLen))}%`
        : f.scale < 0
          ? formatMicroDecimalString(f.valueMicro, Math.min(6, Math.max(0, -f.scale + rawFracLen)))
          : f.sign === "-" && !f.rawText.startsWith("-") && !f.rawText.startsWith("(")
            ? `(${f.rawText})`
            : f.rawText;

      const { unitStepMicro } = computeIxbrlInterval(
        f.valueMicro,
        f.decimals,
        f.scale,
        rawFracLen,
        f.isPercent,
        roundingMode,
      );

      // RT10-02 & RT10-17: Explicit ParsedFinancialNumber construction (ZERO `{ ...null }`, exact XBRL interval!)
      const exactParsed: ParsedFinancialNumber = {
        raw: displayStr,
        valueMicro: f.valueMicro,
        displayedValueMicro: scaleMult > 1n ? f.valueMicro / scaleMult : f.valueMicro,
        unitStepMicro,
        scaleMultiplier: scaleMult,
        displayedDecimals: rawFracLen,
        isPercent: f.isPercent,
        isBps: false,
        isZeroDash: f.valueMicro === 0n && /^[-—–]$/.test(f.rawText),
        isNegativeParen: f.valueMicro < 0n,
        currency: f.currency,
        localeUsed: sawEuFormat ? "EU" : "US",
        interval: f.interval,
        preserveExactInterval: true,
      };

      const cell: PdfNumericCell = {
        id: f.id,
        page: 1,
        rowIndex: rowIdx,
        colIndex: colIdx,
        rowLabel: label,
        colHeader: period,
        bbox: { page: 1, x: 40 + colIdx * 90, y: 40 + rowIdx * 16, w: 80, h: 14, pageWidth: 612, pageHeight: 792 },
        rawText: displayStr,
        parsed: exactParsed,
        appliedScale: scaleMult,
        scaleSource: scaleMult > 1n ? "banner" : "none",
        isSubtotal: false,
        isTotal: /^total\b/i.test(label),
        underlineKind: /^total\b/i.test(label) ? "double" : "none",
        extractionConfidence: "EXACT",
      };
      rowCells.push(cell);
      allCells.push(cell);
    }
    if (rowCells.length > 0) {
      rows.push({
        rowIndex: rowIdx++,
        label,
        isSubtotal: false,
        isTotal: /^total\b/i.test(label),
        underlineKind: /^total\b/i.test(label) ? "double" : "none",
        cells: rowCells,
      });
    }
  }

  const tables: PdfExtractedTable[] =
    rows.length > 0
      ? [
          {
            id: "ixbrl_consolidated_1",
            page: 1,
            title: `Inline XBRL Consolidated Facts (${fileName})`,
            bannerScale: 1n,
            headers: periods,
            rows,
          },
        ]
      : [];

  const warnings: string[] = [];
  if (facts.length > 0 && allCells.length === 0) {
    warnings.push("[AMBER] IXBRL_ALL_DIMENSIONAL: All extracted iXBRL facts were dimensional segment facts (0 consolidated totals found).");
  }
  for (const tf of tagFindings) {
    warnings.push(`[${tf.severity}] ${tf.kind}: ${tf.detail}`);
  }

  const asDocumentModel: PdfExtractionResult = {
    fileName,
    sha256Hex,
    pageCount: 1,
    // RT10-01: Flag scanned/unextractable if 0 facts OR 0 consolidated tie-out cells!
    isScannedOrLowText: facts.length === 0 || allCells.length === 0,
    scannedPages: [],
    brokenCmapPages: [],
    detectedLocale: sawEuFormat ? "EU" : "US",
    tables,
    narrativeClaims: [],
    allNumericCells: allCells,
    warnings,
  };

  return {
    fileName,
    sha256Hex,
    contexts,
    units,
    facts,
    tagFindings,
    asDocumentModel,
  };
}
