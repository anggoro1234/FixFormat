import type {
  CellConversionStatus,
  ColumnAnalysis,
  ColumnOverride,
  CsvDelimiter,
  DecimalFormat,
  EffectiveColumnType,
  NormalizationSettings,
  NormalizedCell,
  ParsedSheet,
  RawCell,
  SheetNormalizationResult,
  TargetNumberFormat,
} from './types';

/** Convert 0-based column index to Excel column letters (0 -> A, 25 -> Z, 26 -> AA) */
export function indexToExcelCol(colIndex: number): string {
  let n = colIndex + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

/** Auto-detect CSV delimiter among ',', ';', and '\t' using line-consistency scoring */
export function detectCsvDelimiter(csvText: string): ',' | ';' | '\t' {
  const candidates: Array<',' | ';' | '\t'> = [';', ',', '\t'];
  const lines = csvText
    .replace(/^\uFEFF/, '')
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l.length > 0)
    .slice(0, 20);

  if (lines.length === 0) return ',';

  let bestDelimiter: ',' | ';' | '\t' = ',';
  let bestScore = -1;

  for (const delim of candidates) {
    const counts = lines.map((line) => countDelimiterOutsideQuotes(line, delim));
    const nonZero = counts.filter((c) => c > 0);
    if (nonZero.length === 0) continue;

    const firstCount = counts[0];
    const matchingLines = counts.filter((c) => c === firstCount && c > 0).length;
    const consistency = matchingLines / lines.length;
    const avgCount = nonZero.reduce((a, b) => a + b, 0) / lines.length;

    // Prioritize high line-to-line consistency and higher column count
    const score = consistency * 100 + avgCount * 2 + (delim === ';' ? 0.1 : 0);
    if (score > bestScore) {
      bestScore = score;
      bestDelimiter = delim;
    }
  }

  return bestDelimiter;
}

function countDelimiterOutsideQuotes(line: string, delimiter: string): number {
  let inQuotes = false;
  let count = 0;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (!inQuotes && ch === delimiter) {
      count++;
    }
  }
  return count;
}

/** Parse RFC-4180 CSV text into a ParsedSheet preserving exact raw string values */
export function parseCsvToSheet(
  csvText: string,
  sheetName: string,
  delimiterOption: CsvDelimiter = 'auto'
): { sheet: ParsedSheet; detectedDelimiter: ',' | ';' | '\t' } {
  const cleanText = csvText.replace(/^\uFEFF/, '');
  const detectedDelimiter = detectCsvDelimiter(cleanText);
  const delimiter = delimiterOption === 'auto' ? detectedDelimiter : delimiterOption;

  const matrix: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < cleanText.length; i++) {
    const ch = cleanText[i];
    if (inQuotes) {
      if (ch === '"') {
        if (cleanText[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === delimiter) {
        row.push(field);
        field = '';
      } else if (ch === '\r') {
        if (cleanText[i + 1] === '\n') i++;
        row.push(field);
        matrix.push(row);
        row = [];
        field = '';
      } else if (ch === '\n') {
        row.push(field);
        matrix.push(row);
        row = [];
        field = '';
      } else {
        field += ch;
      }
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    matrix.push(row);
  }

  // Drop trailing completely empty rows
  while (matrix.length > 0 && matrix[matrix.length - 1].every((c) => c.trim() === '')) {
    matrix.pop();
  }

  if (matrix.length === 0) {
    return {
      sheet: { name: sheetName, headers: [], rows: [] },
      detectedDelimiter,
    };
  }

  const maxCols = Math.max(...matrix.map((r) => r.length));
  const rawHeaders = matrix[0];
  const headers = Array.from({ length: maxCols }, (_, idx) => {
    const val = (rawHeaders[idx] ?? '').trim();
    return val || `Column ${indexToExcelCol(idx)}`;
  });

  const rows: RawCell[][] = matrix.slice(1).map((rawRow) =>
    Array.from({ length: maxCols }, (_, colIdx) => {
      const val = rawRow[colIdx] ?? '';
      if (val.trim() === '') {
        return { rawValue: null, displayText: '', rawType: 'empty' };
      }
      return { rawValue: val, displayText: val, rawType: 'string' };
    })
  );

  return {
    sheet: { name: sheetName, headers, rows },
    detectedDelimiter,
  };
}

/** Header patterns that strongly indicate Text/ID/Code columns */
const ID_HEADER_PATTERNS = [
  /\bbarcode\b/i,
  /\bean\b/i,
  /\bupc\b/i,
  /\bsku\b/i,
  /\bkode\b/i,
  /\bcode\b/i,
  /\bid\b/i,
  /_id$/i,
  /^id_/i,
  /\bnik\b/i,
  /\bnpwp\b/i,
  /\brekening\b/i,
  /\bno\.?\s*rek/i,
  /\bphone\b/i,
  /\btelp\b/i,
  /\btelepon\b/i,
  /\bhp\b/i,
  /\bwhatsapp\b/i,
  /\bwa\b/i,
  /\binvoice\b/i,
  /\bfaktur\b/i,
  /\bresi\b/i,
  /\bawb\b/i,
  /\bzip\b/i,
  /\bkode\s*pos\b/i,
  /\bnomor\b/i,
  /^no\.?$/i,
  /^no\.?\s+(?!nominal)/i,
  /\bserial\b/i,
  /\bref\b/i,
  /\bnota\b/i,
  /\bkuitansi\b/i,
];

const MONETARY_OR_NUMERIC_HEADER_PATTERNS = [
  /\btotal\b/i,
  /\bsubtotal\b/i,
  /\bnominal\b/i,
  /\bnilai\b/i,
  /\bjumlah\b/i,
  /\bharga\b/i,
  /\bamount\b/i,
  /\bprice\b/i,
  /\bbayar\b/i,
  /\btagihan\b/i,
  /\bdiskon\b/i,
  /\bdiscount\b/i,
  /\bpajak\b/i,
  /\bppn\b/i,
  /\btax\b/i,
  /\bqty\b/i,
  /\bsaldo\b/i,
  /\bomzet\b/i,
  /\bbiaya\b/i,
  /\bcost\b/i,
  /\bmargin\b/i,
  /\bprofit\b/i,
  /\bnet\b/i,
  /\bgross\b/i,
  /\btunai\b/i,
  /\bkembalian\b/i,
];

const DATE_HEADER_PATTERNS = [
  /\btanggal\b/i,
  /\btgl\b/i,
  /\bdate\b/i,
  /\bperiode\b/i,
  /\bperiod\b/i,
  /\bwaktu\b/i,
  /\bcreated\b/i,
  /\bupdated\b/i,
  /\bjatuh\s*tempo\b/i,
  /\bdue\b/i,
];

const INDONESIAN_MONTHS: Record<string, number> = {
  jan: 1,
  januari: 1,
  january: 1,
  feb: 2,
  februari: 2,
  february: 2,
  peb: 2,
  pebruari: 2,
  mar: 3,
  maret: 3,
  march: 3,
  apr: 4,
  april: 4,
  mei: 5,
  may: 5,
  jun: 6,
  juni: 6,
  june: 6,
  jul: 7,
  juli: 7,
  july: 7,
  agu: 8,
  agt: 8,
  agustus: 8,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  okt: 10,
  oktober: 10,
  oct: 10,
  october: 10,
  nov: 11,
  nop: 11,
  november: 11,
  des: 12,
  desember: 12,
  dec: 12,
  december: 12,
};

/** Detect whether a raw string looks like a protected ID / barcode / phone number */
export function isProtectedIdentifierString(value: string): boolean {
  const trimmed = value.replace(/[\u00A0\u200B\uFEFF]/g, ' ').trim();
  if (!trimmed) return false;

  // Leading zero followed by 2+ digits with no decimal separator (e.g., 0899123456789, 08123456789, 00123)
  if (/^0\d{2,}$/.test(trimmed)) return true;

  // Long pure digit string (>= 11 digits) without currency or separators (EAN-13, NIK-16, Account #)
  if (/^\d{11,}$/.test(trimmed)) return true;

  // Phone number format with +62 or leading 0 and hyphens/spaces (e.g., 021-7894512 or +62 812-3456-7890)
  if (/^(?:\+62|62|0)\d{2,3}[-\s]\d{3,8}(?:[-\s]\d{3,5})?$/.test(trimmed)) return true;

  return false;
}

export interface NumberParseResult {
  ok: boolean;
  value: number | null;
  isPercent?: boolean;
  wasModified: boolean;
  reason?: string;
  /** Exact decimal places present in the source value */
  decimalPlaces?: number;
}

export interface ColumnLocaleHint {
  /** True if the column predominantly uses Indonesian dot-thousands / comma-decimal */
  prefersIndonesian?: boolean;
  /** True if the column predominantly uses US comma-thousands / dot-decimal */
  prefersUs?: boolean;
  /** When true (only for columns already classified as numeric), standalone "-" converts to 0 */
  allowDashZero?: boolean;
}

/**
 * Parse an Indonesian or International formatted numeric string into a true IEEE-754 JS number.
 * Handles Rp / IDR prefixes, NBSP, accounting parentheses, trailing minus, Unicode minus,
 * Indonesian dot-thousands / comma-decimal, and US comma-thousands / dot-decimal.
 */
export function parseLocaleNumber(
  rawInput: string | number | boolean | Date | null,
  hint: ColumnLocaleHint = {}
): NumberParseResult {
  if (rawInput === null || rawInput === undefined) {
    return { ok: true, value: null, wasModified: false };
  }

  if (typeof rawInput === 'number') {
    if (!Number.isFinite(rawInput)) {
      return { ok: false, value: null, wasModified: false, reason: 'Non-finite numeric value' };
    }
    return {
      ok: true,
      value: rawInput,
      wasModified: false,
      decimalPlaces: countNumberFractionDigits(rawInput),
    };
  }

  if (typeof rawInput === 'boolean' || rawInput instanceof Date) {
    return { ok: false, value: null, wasModified: false, reason: 'Non-numeric cell type' };
  }

  // Normalize all exotic whitespace (NBSP, narrow NBSP, thin space, zero-width)
  let s = rawInput.replace(/[\u00A0\u2009\u202F\u2007\u200B\uFEFF\t]/g, ' ').trim();
  if (s === '') {
    return { ok: true, value: null, wasModified: false };
  }

  const originalClean = s;
  let isNegative = false;
  let isPercent = false;
  const notes: string[] = [];

  // Strip leading Excel text-escape apostrophe (e.g. '71,800.00 or '1.250.000)
  if (s.startsWith("'") && s.length > 1) {
    s = s.slice(1).trim();
    notes.push('Stripped leading Excel text apostrophe');
  }

  // Normalize Unicode minus sign (U+2212), en-dash (U+2013), and em-dash (U+2014) to ASCII hyphen
  if (/[\u2212\u2013\u2014]/.test(s)) {
    s = s.replace(/[\u2212\u2013\u2014]/g, '-');
    notes.push('Normalized Unicode minus');
  }

  // Standalone accounting dash zero (only when column is already classified as numeric)
  if (s === '-' && hint.allowDashZero) {
    return {
      ok: true,
      value: 0,
      wasModified: true,
      decimalPlaces: 0,
      reason: 'Converted accounting dash zero',
    };
  }

  // Check accounting parentheses wrapping the whole string, e.g. (1.250.000,50) or (Rp 1.250.000)
  if (s.startsWith('(') && s.endsWith(')')) {
    isNegative = true;
    s = s.slice(1, -1).trim();
    notes.push('Accounting parentheses negative');
  }

  // Strip leading sign before currency, e.g. -Rp 1.250.000 or +Rp 500
  if (s.startsWith('-')) {
    isNegative = !isNegative;
    s = s.slice(1).trim();
  } else if (s.startsWith('+')) {
    s = s.slice(1).trim();
  }

  // Strip currency prefixes & suffixes: Rp, Rp., IDR, USD, $
  const currencyPrefixMatch = s.match(/^(?:rp\.?|idr|usd|\$)\s*/i);
  if (currencyPrefixMatch) {
    s = s.slice(currencyPrefixMatch[0].length).trim();
    notes.push('Stripped currency prefix');
  }

  const currencySuffixMatch = s.match(/\s*(?:rp\.?|idr|usd)$/i);
  if (currencySuffixMatch) {
    s = s.slice(0, s.length - currencySuffixMatch[0].length).trim();
    notes.push('Stripped currency suffix');
  }

  // Check parentheses AFTER currency prefix, e.g. Rp (450.000,00)
  if (s.startsWith('(') && s.endsWith(')')) {
    isNegative = !isNegative;
    s = s.slice(1, -1).trim();
    notes.push('Accounting parentheses negative');
  }

  // Accounting zero representation after stripping currency: "Rp -" or "IDR -"
  if (s === '-' && currencyPrefixMatch) {
    return {
      ok: true,
      value: 0,
      wasModified: true,
      decimalPlaces: 0,
      reason: 'Converted accounting dash zero',
    };
  }

  // Strip sign after currency, e.g. Rp -1.250.000
  if (s.startsWith('-')) {
    isNegative = !isNegative;
    s = s.slice(1).trim();
  } else if (s.startsWith('+')) {
    s = s.slice(1).trim();
  }

  // Check trailing minus sign, e.g. 1.250.000,00-
  if (s.endsWith('-')) {
    isNegative = !isNegative;
    s = s.slice(0, -1).trim();
    notes.push('Trailing minus negative');
  }

  // Check trailing percent sign, e.g. 11,5%
  if (s.endsWith('%')) {
    isPercent = true;
    s = s.slice(0, -1).trim();
    notes.push('Parsed percentage');
  }

  // Strip internal spaces used as thousands grouping only if strictly digits+separators+spaces
  // First reject if any letters or unexpected symbols remain
  if (!/^[\d.,\s]+$/.test(s) || !/\d/.test(s)) {
    return {
      ok: false,
      value: null,
      wasModified: false,
      reason: `Contains non-numeric characters ("${originalClean}")`,
    };
  }

  // Remove space thousands separators (e.g. "1 250 000,50")
  if (/\s/.test(s)) {
    // Reject spaces around a decimal or irregular spacing like "12 34"
    if (/^\d{1,3}(?:\s\d{3})+(?:[.,]\d+)?$/.test(s)) {
      s = s.replace(/\s+/g, '');
      notes.push('Removed space grouping');
    } else {
      return {
        ok: false,
        value: null,
        wasModified: false,
        reason: `Ambiguous spacing in number ("${originalClean}")`,
      };
    }
  }

  const dotCount = (s.match(/\./g) || []).length;
  const commaCount = (s.match(/,/g) || []).length;

  let canonical = s;

  if (dotCount > 0 && commaCount > 0) {
    const lastDot = s.lastIndexOf('.');
    const lastComma = s.lastIndexOf(',');
    if (lastComma > lastDot) {
      // Indonesian / European format: 1.250.000,50
      const [intPart, fracPart] = s.split(',');
      if (commaCount > 1 || !isValidThousandsGrouped(intPart, '.')) {
        return {
          ok: false,
          value: null,
          wasModified: false,
          reason: `Malformed Indonesian grouping ("${originalClean}")`,
        };
      }
      canonical = `${intPart.replace(/\./g, '')}.${fracPart}`;
      notes.push('Indonesian locale to US decimal');
    } else {
      // US / International format: 1,250,000.50
      const [intPart, fracPart] = s.split('.');
      if (dotCount > 1 || !isValidThousandsGrouped(intPart, ',')) {
        return {
          ok: false,
          value: null,
          wasModified: false,
          reason: `Malformed US grouping ("${originalClean}")`,
        };
      }
      canonical = `${intPart.replace(/,/g, '')}.${fracPart}`;
      notes.push('Parsed US formatted string');
    }
  } else if (commaCount > 0) {
    if (commaCount > 1) {
      // Multiple commas -> must be US thousands grouping (e.g., 1,250,000)
      if (!isValidThousandsGrouped(s, ',')) {
        return {
          ok: false,
          value: null,
          wasModified: false,
          reason: `Malformed comma grouping ("${originalClean}")`,
        };
      }
      canonical = s.replace(/,/g, '');
      notes.push('Removed US thousands commas');
    } else {
      // Single comma: 12,50 vs 0,125 vs 1,250
      const [intPart, fracPart] = s.split(',');
      if (fracPart.length === 0) {
        return {
          ok: false,
          value: null,
          wasModified: false,
          reason: `Trailing comma without decimals ("${originalClean}")`,
        };
      }
      const looksLikeUsThousands =
        fracPart.length === 3 &&
        intPart.length >= 1 &&
        intPart.length <= 3 &&
        intPart !== '0' &&
        (Boolean(currencyPrefixMatch) ||
          Boolean(currencySuffixMatch) ||
          (Boolean(hint.prefersUs) && !hint.prefersIndonesian));

      if (looksLikeUsThousands) {
        canonical = `${intPart}${fracPart}`;
        notes.push('Removed US thousands comma');
      } else {
        // Indonesian decimal comma (e.g., 12,50 -> 12.5, 0,125 -> 0.125)
        canonical = `${intPart}.${fracPart}`;
        notes.push('Converted decimal comma to dot');
      }
    }
  } else if (dotCount > 0) {
    if (dotCount > 1) {
      // Multiple dots -> clearly Indonesian thousands grouping (e.g., 1.250.000)
      if (!isValidThousandsGrouped(s, '.')) {
        return {
          ok: false,
          value: null,
          wasModified: false,
          reason: `Malformed dot grouping ("${originalClean}")`,
        };
      }
      canonical = s.replace(/\./g, '');
      notes.push('Removed Indonesian thousands dots');
    } else {
      // Single dot: 45.000 (Indonesian thousands) vs 12.50 / 0.125 (decimal)
      const [intPart, fracPart] = s.split('.');
      if (fracPart.length === 0) {
        return {
          ok: false,
          value: null,
          wasModified: false,
          reason: `Trailing dot without decimals ("${originalClean}")`,
        };
      }
      const isIndonesianThousands =
        fracPart.length === 3 &&
        intPart.length >= 1 &&
        intPart.length <= 3 &&
        intPart !== '0' &&
        (!hint.prefersUs || Boolean(currencyPrefixMatch) || Boolean(hint.prefersIndonesian));

      if (isIndonesianThousands) {
        canonical = `${intPart}${fracPart}`;
        notes.push('Removed Indonesian thousands dot');
      } else {
        canonical = s;
      }
    }
  }

  const parsed = Number(canonical);
  if (!Number.isFinite(parsed)) {
    return {
      ok: false,
      value: null,
      wasModified: false,
      reason: `Could not parse number ("${originalClean}")`,
    };
  }

  let finalValue = isNegative ? -parsed : parsed;
  if (isPercent) {
    finalValue = Number((finalValue / 100).toPrecision(12));
  }
  if (Object.is(finalValue, -0)) {
    finalValue = 0;
  }

  const canonicalDotIdx = canonical.indexOf('.');
  const decimalPlaces =
    canonicalDotIdx >= 0 ? Math.min(canonical.length - canonicalDotIdx - 1, 10) : 0;

  return {
    ok: true,
    value: finalValue,
    isPercent,
    wasModified: true, // Always true when converting from string to true numeric cell
    decimalPlaces,
    reason: notes.length > 0 ? notes.join('; ') : 'Converted numeric text to true number',
  };
}

function countNumberFractionDigits(val: number): number {
  if (!Number.isFinite(val) || Number.isInteger(val)) return 0;
  const s = val.toString();
  if (s.includes('e') || s.includes('E')) {
    const fixed = val.toFixed(10).replace(/0+$/, '');
    const dot = fixed.indexOf('.');
    return dot >= 0 ? fixed.length - dot - 1 : 0;
  }
  const dot = s.indexOf('.');
  return dot >= 0 ? Math.min(s.length - dot - 1, 10) : 0;
}

function inferNumFmtDecimals(numFmt?: string): number | null {
  if (!numFmt) return null;
  // Take first positive section of Excel format code (before ';') and strip quoted literals
  const section = numFmt.split(';')[0].replace(/"[^"]*"/g, '');
  const match = section.match(/\.(0+|#+)/);
  if (!match) return null;
  return Math.min(match[1].length, 10);
}

function isValidThousandsGrouped(part: string, sep: '.' | ','): boolean {
  const escaped = sep === '.' ? '\\.' : ',';
  const regex = new RegExp(`^\\d{1,3}(?:${escaped}\\d{3})+$`);
  return regex.test(part);
}

/** Parse common Indonesian & ISO date strings into YYYY-MM-DD */
export function parseLocaleDate(
  rawInput: string | number | boolean | Date | null
): { ok: boolean; isoDate: string | null; wasModified: boolean; reason?: string } {
  if (rawInput === null || rawInput === undefined) {
    return { ok: true, isoDate: null, wasModified: false };
  }

  if (rawInput instanceof Date && !Number.isNaN(rawInput.getTime())) {
    const y = rawInput.getFullYear();
    const m = String(rawInput.getMonth() + 1).padStart(2, '0');
    const d = String(rawInput.getDate()).padStart(2, '0');
    return { ok: true, isoDate: `${y}-${m}-${d}`, wasModified: false };
  }

  if (typeof rawInput === 'number') {
    // Excel serial date (between 1950 and 2100 roughly 18264..73050)
    if (rawInput >= 18264 && rawInput <= 73050) {
      const wholeDays = Math.floor(rawInput);
      const fracDay = rawInput - wholeDays;
      const utcDays = wholeDays - 25569;
      const date = new Date(utcDays * 86400 * 1000);
      const y = date.getUTCFullYear();
      const m = String(date.getUTCMonth() + 1).padStart(2, '0');
      const d = String(date.getUTCDate()).padStart(2, '0');
      if (fracDay > 0.00001) {
        const totalSecs = Math.round(fracDay * 86400);
        const hh = String(Math.floor(totalSecs / 3600) % 24).padStart(2, '0');
        const mm = String(Math.floor((totalSecs % 3600) / 60)).padStart(2, '0');
        const ss = String(totalSecs % 60).padStart(2, '0');
        return {
          ok: true,
          isoDate: `${y}-${m}-${d} ${hh}:${mm}:${ss}`,
          wasModified: true,
          reason: 'Converted Excel serial date-time',
        };
      }
      return { ok: true, isoDate: `${y}-${m}-${d}`, wasModified: true, reason: 'Converted Excel serial date' };
    }
    return { ok: false, isoDate: null, wasModified: false, reason: 'Number outside valid date range' };
  }

  if (typeof rawInput !== 'string') {
    return { ok: false, isoDate: null, wasModified: false, reason: 'Invalid date value' };
  }

  const s = rawInput.replace(/[\u00A0\u200B]/g, ' ').trim();
  if (!s) return { ok: true, isoDate: null, wasModified: false };

  // Split optional trailing time component (e.g. "17-12-2026 20:59:06" or "2026-12-17T20:59:06")
  let datePart = s;
  let timeSuffix = '';
  const timeMatch = s.match(/^(.*?)(?:[T\s]+)(\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (timeMatch) {
    const hh = Number(timeMatch[2]);
    const mm = Number(timeMatch[3]);
    const ss = timeMatch[4] !== undefined ? Number(timeMatch[4]) : null;
    if (hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59 && (ss === null || (ss >= 0 && ss <= 59))) {
      datePart = timeMatch[1].trim();
      timeSuffix =
        ss !== null
          ? ` ${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')}`
          : ` ${String(hh).padStart(2, '0')}:${String(mm).padStart(2, '0')}`;
    }
  }

  // ISO YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = datePart.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    if (isValidCalendarDate(y, m, d)) {
      const iso = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}${timeSuffix}`;
      return {
        ok: true,
        isoDate: iso,
        wasModified: iso !== s,
        reason: iso !== s ? 'Standardized ISO date' : undefined,
      };
    }
  }

  // DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY (standard Indonesian date order)
  const dmyMatch = datePart.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/);
  if (dmyMatch) {
    const d = Number(dmyMatch[1]);
    const m = Number(dmyMatch[2]);
    let y = Number(dmyMatch[3]);
    if (y < 100) y += y >= 70 ? 1900 : 2000;
    if (isValidCalendarDate(y, m, d)) {
      const iso = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}${timeSuffix}`;
      return {
        ok: true,
        isoDate: iso,
        wasModified: true,
        reason: timeSuffix ? 'Indonesian DD/MM/YYYY date-time to ISO' : 'Indonesian DD/MM/YYYY to ISO date',
      };
    }
  }

  // DD Mon YYYY (e.g. "15 Agu 2026", "03 Mei 2026", "12 Jan 2026")
  const namedMatch = datePart.match(/^(\d{1,2})\s+([A-Za-z]+)\.?\s+(\d{2,4})$/);
  if (namedMatch) {
    const d = Number(namedMatch[1]);
    const monthKey = namedMatch[2].toLowerCase();
    const m = INDONESIAN_MONTHS[monthKey];
    let y = Number(namedMatch[3]);
    if (y < 100) y += y >= 70 ? 1900 : 2000;
    if (m && isValidCalendarDate(y, m, d)) {
      const iso = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}${timeSuffix}`;
      return { ok: true, isoDate: iso, wasModified: true, reason: 'Normalized Indonesian month name' };
    }
  }

  return { ok: false, isoDate: null, wasModified: false, reason: `Unrecognized date format ("${s}")` };
}

function isValidCalendarDate(y: number, m: number, d: number): boolean {
  if (y < 1900 || y > 2150 || m < 1 || m > 12 || d < 1 || d > 31) return false;
  const dt = new Date(Date.UTC(y, m - 1, d));
  return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d;
}

/** Infer column locale preference across all values in a column */
function inferColumnLocaleHint(cells: RawCell[], header = ''): ColumnLocaleHint {
  let idSignals = 0;
  let usSignals = 0;
  let singleCommaThreeDigits = 0;
  let singleCommaThreeDigitsRound = 0;
  let commaShortDecimals = 0;

  for (const cell of cells) {
    if (typeof cell.rawValue !== 'string') continue;
    const s = cell.rawValue.replace(/[\u00A0\u200B]/g, ' ').trim().replace(/^'/, '').trim();
    if (!s) continue;

    if (/\d\.\d{3},\d+/.test(s)) idSignals += 2;
    if (/\d\.\d{3}\.\d{3}/.test(s)) idSignals += 2;
    if (/^\(?-?\d+,\d{1,2}\)?-?$/.test(s)) {
      idSignals += 1;
      commaShortDecimals += 1;
    }

    if (/\d,\d{3}\.\d+/.test(s)) usSignals += 2;
    if (/\d,\d{3},\d{3}/.test(s)) usSignals += 2;
    if (/^\(?-?\d+\.\d{1,2}\)?-?$/.test(s)) usSignals += 1;

    // Currency prefix alone only signals Indonesian if it doesn't use US separators
    if (/\b(?:rp\.?|idr)\b/i.test(s) && !/\d,\d{3}(?:\.\d+)?/.test(s)) {
      idSignals += 2;
    }

    // Track comma-thousands candidates without decimals (e.g. "71,800", "9,000")
    if (/^\(?-?[1-9]\d{0,2},\d{3}\)?-?$/.test(s)) {
      singleCommaThreeDigits += 1;
      if (/,\d00\)?-?$/.test(s)) singleCommaThreeDigitsRound += 1;
    }
  }

  // If no explicit mixed separator appeared, treat columns of pure "71,800 / 9,000" amounts as US thousands
  if (usSignals === 0 && idSignals === 0 && singleCommaThreeDigits > 0 && commaShortDecimals === 0) {
    const headerIsMonetary = MONETARY_OR_NUMERIC_HEADER_PATTERNS.some((re) => re.test(header.trim()));
    if (headerIsMonetary || singleCommaThreeDigitsRound > 0) {
      usSignals += 2;
    }
  }

  return {
    prefersIndonesian: idSignals > usSignals,
    prefersUs: usSignals > idSignals,
  };
}

/** Auto-classify a column into numeric, text, or date with human-readable explanation */
export function detectColumnType(
  header: string,
  cells: RawCell[]
): { detectedType: EffectiveColumnType; reason: string; hint: ColumnLocaleHint } {
  const hint = inferColumnLocaleHint(cells, header);
  const nonEmpty = cells.filter((c) => c.rawType !== 'empty' && c.displayText.trim() !== '');

  if (nonEmpty.length === 0) {
    return { detectedType: 'text', reason: 'Empty column', hint };
  }

  // 1. Check ID / Barcode / SKU header heuristics first
  const headerTrimmed = header.trim();
  const headerLooksLikeId = ID_HEADER_PATTERNS.some((re) => re.test(headerTrimmed));
  const headerLooksMonetary = MONETARY_OR_NUMERIC_HEADER_PATTERNS.some((re) => re.test(headerTrimmed));
  let protectedIdCount = 0;
  for (const cell of nonEmpty) {
    if (typeof cell.rawValue === 'string' && isProtectedIdentifierString(cell.rawValue)) {
      protectedIdCount++;
    } else if (typeof cell.rawValue === 'number' && String(Math.trunc(Math.abs(cell.rawValue))).length >= 13) {
      protectedIdCount++;
    }
  }

  if (headerLooksLikeId && protectedIdCount > 0) {
    return {
      detectedType: 'text',
      reason: 'Protected ID / barcode column (leading zeros preserved)',
      hint,
    };
  }
  if (protectedIdCount / nonEmpty.length >= 0.4) {
    return {
      detectedType: 'text',
      reason: 'Detected barcode or leading-zero identifier values',
      hint,
    };
  }
  if (headerLooksLikeId && !headerLooksMonetary) {
    return {
      detectedType: 'text',
      reason: 'Header indicates code or identifier',
      hint,
    };
  }

  // 2. Check Date heuristics — preserve original date formatting by default so values stay actual
  // (users can still explicitly opt in to ISO YYYY-MM-DD via Column Type Overrides)
  const headerLooksLikeDate = DATE_HEADER_PATTERNS.some((re) => re.test(headerTrimmed));
  let dateValidCount = 0;
  for (const cell of nonEmpty) {
    if (cell.rawType === 'date') {
      dateValidCount++;
    } else if (typeof cell.rawValue === 'string') {
      const res = parseLocaleDate(cell.rawValue);
      if (res.ok && res.isoDate) dateValidCount++;
    }
  }
  if (dateValidCount / nonEmpty.length >= 0.6 || (headerLooksLikeDate && dateValidCount > 0)) {
    return {
      detectedType: 'text',
      reason: 'Date column (preserved as original)',
      hint,
    };
  }

  // 3. Check Numeric heuristics
  let numericValidCount = 0;
  let alreadyNumberCount = 0;
  let localeTextNumericCount = 0;

  for (const cell of nonEmpty) {
    if (cell.rawType === 'number') {
      numericValidCount++;
      alreadyNumberCount++;
    } else if (typeof cell.rawValue === 'string') {
      const res = parseLocaleNumber(cell.rawValue, hint);
      if (res.ok && res.value !== null) {
        numericValidCount++;
        localeTextNumericCount++;
      }
    }
  }

  if (numericValidCount / nonEmpty.length >= 0.6) {
    const reason =
      localeTextNumericCount > 0
        ? hint.prefersIndonesian
          ? 'Indonesian numeric text detected'
          : 'Numeric text strings detected'
        : alreadyNumberCount > 0
          ? 'Native numeric column'
          : 'Numeric values detected';
    return { detectedType: 'numeric', reason, hint };
  }

  return { detectedType: 'text', reason: 'Text labels', hint };
}

/** Format a true JS number according to TargetNumberFormat and DecimalFormat for UI preview */
export function formatNormalizedNumber(
  value: number,
  targetFormat: TargetNumberFormat,
  decimalFormat: DecimalFormat,
  isPercent = false,
  exactDecimals?: number
): string {
  if (isPercent) {
    const pct = Number((value * 100).toPrecision(12));
    const digits =
      decimalFormat === 'preserve'
        ? Math.min(Math.max(0, exactDecimals ?? countNumberFractionDigits(pct)), 6)
        : decimalFormat === 'two_decimals'
          ? 2
          : 0;
    return `${pct.toLocaleString('en-US', {
      minimumFractionDigits: digits,
      maximumFractionDigits: digits,
      useGrouping: false,
    })}%`;
  }

  const digits =
    decimalFormat === 'preserve'
      ? Math.min(Math.max(0, exactDecimals ?? countNumberFractionDigits(value)), 10)
      : decimalFormat === 'two_decimals'
        ? 2
        : 0;

  if (targetFormat === 'plain_numeric') {
    return value.toFixed(digits);
  }

  return value.toLocaleString('en-US', {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
    useGrouping: true,
  });
}

/** Return the Excel numFmt string (`z`) matching the user's format settings */
export function getExcelNumFmt(
  targetFormat: TargetNumberFormat,
  decimalFormat: DecimalFormat,
  isPercent = false,
  exactDecimals?: number
): string {
  if (decimalFormat === 'preserve') {
    const d = Math.min(Math.max(0, exactDecimals ?? 0), 10);
    const frac = d > 0 ? `.${'0'.repeat(d)}` : '';
    if (isPercent) {
      return `0${frac}%`;
    }
    if (targetFormat === 'plain_numeric') {
      return `0${frac}`;
    }
    return `#,##0${frac}`;
  }

  if (isPercent) {
    return decimalFormat === 'two_decimals' ? '0.00%' : '0%';
  }
  if (targetFormat === 'plain_numeric') {
    return decimalFormat === 'two_decimals' ? '0.00' : '0';
  }
  return decimalFormat === 'two_decimals' ? '#,##0.00' : '#,##0';
}

/** Run full normalization analysis on a parsed sheet */
export function normalizeSheet(
  sheet: ParsedSheet,
  settings: NormalizationSettings
): SheetNormalizationResult {
  const totalRows = sheet.rows.length;
  const totalCols = sheet.headers.length;

  // Step 1: Detect column types & compute effective type with user overrides
  const columnMeta = sheet.headers.map((header, colIndex) => {
    const colCells = sheet.rows.map((row) => row[colIndex] ?? { rawValue: null, displayText: '', rawType: 'empty' as const });
    const { detectedType, reason, hint } = detectColumnType(header, colCells);
    const override: ColumnOverride = settings.columnOverrides[colIndex] ?? 'auto';
    const effectiveType: EffectiveColumnType = override === 'auto' ? detectedType : override;
    return {
      colIndex,
      header,
      excelCol: indexToExcelCol(colIndex),
      detectedType,
      override,
      effectiveType,
      detectionReason: reason,
      hint,
    };
  });

  // Step 2: Normalize every cell
  const normalizedRows: NormalizedCell[][] = [];
  const diffEntries: NormalizedCell[] = [];
  const warningRowIndices = new Set<number>();

  let convertedCells = 0;
  let unchangedCells = 0;
  let warningCells = 0;
  let emptyCells = 0;

  const colStats = columnMeta.map((meta) => ({
    ...meta,
    nonEmptyCount: 0,
    convertedCount: 0,
    unchangedCount: 0,
    warningCount: 0,
    rawExcelSum: 0,
    normalizedSum: 0,
    recoveredDelta: 0,
    alreadyNumericCount: 0,
    percentCount: 0,
    maxDecimalPlaces: 0,
  }));

  for (let rowIndex = 0; rowIndex < totalRows; rowIndex++) {
    const rawRow = sheet.rows[rowIndex];
    const normRow: NormalizedCell[] = [];

    for (let colIndex = 0; colIndex < totalCols; colIndex++) {
      const rawCell: RawCell = rawRow[colIndex] ?? { rawValue: null, displayText: '', rawType: 'empty' };
      const col = colStats[colIndex];
      const excelRef = `${col.excelCol}${rowIndex + 2}`;

      const isBlank = rawCell.rawType === 'empty' || rawCell.displayText.trim() === '';
      if (isBlank) {
        emptyCells++;
        normRow.push({
          rowIndex,
          colIndex,
          columnHeader: col.header,
          excelRef,
          originalDisplay: '',
          originalType: rawCell.rawType,
          normalizedValue: null,
          formattedPreview: '',
          status: 'empty',
        });
        continue;
      }

      col.nonEmptyCount++;
      let status: CellConversionStatus = 'unchanged';
      let normalizedValue: number | string | null = rawCell.displayText;
      let formattedPreview = rawCell.displayText;
      let reason: string | undefined;
      let isPercent = false;
      let decimalPlaces: number | undefined;

      if (col.effectiveType === 'numeric') {
        if (rawCell.rawType === 'number' && typeof rawCell.rawValue === 'number' && Number.isFinite(rawCell.rawValue)) {
          const valDigits = countNumberFractionDigits(rawCell.rawValue);
          const fmtDigits = inferNumFmtDecimals(rawCell.originalNumFmt);
          decimalPlaces = fmtDigits !== null ? Math.max(valDigits, fmtDigits) : valDigits;
          col.maxDecimalPlaces = Math.max(col.maxDecimalPlaces, decimalPlaces);
          col.rawExcelSum += rawCell.rawValue;
          col.normalizedSum += rawCell.rawValue;
          col.alreadyNumericCount++;
          col.unchangedCount++;
          unchangedCells++;
          status = 'unchanged';
          normalizedValue = rawCell.rawValue;
          formattedPreview = formatNormalizedNumber(
            rawCell.rawValue,
            settings.targetFormat,
            settings.decimalFormat,
            false,
            decimalPlaces
          );
          reason = 'Already true Excel number';
        } else {
          const parsed = parseLocaleNumber(rawCell.rawValue, {
            ...col.hint,
            allowDashZero: true,
          });
          if (parsed.ok && parsed.value !== null) {
            isPercent = Boolean(parsed.isPercent);
            decimalPlaces = parsed.decimalPlaces ?? countNumberFractionDigits(parsed.value);
            col.maxDecimalPlaces = Math.max(col.maxDecimalPlaces, decimalPlaces);
            if (isPercent) col.percentCount++;
            col.normalizedSum += parsed.value;
            col.convertedCount++;
            convertedCells++;
            status = 'converted';
            normalizedValue = parsed.value;
            formattedPreview = formatNormalizedNumber(
              parsed.value,
              settings.targetFormat,
              settings.decimalFormat,
              isPercent,
              decimalPlaces
            );
            reason = parsed.reason;
          } else {
            col.warningCount++;
            warningCells++;
            warningRowIndices.add(rowIndex);
            status = 'warning';
            normalizedValue = rawCell.displayText;
            formattedPreview = rawCell.displayText;
            reason = parsed.reason ?? 'Could not parse as number';
          }
        }
      } else if (col.effectiveType === 'date') {
        const parsed = parseLocaleDate(rawCell.rawValue);
        if (parsed.ok && parsed.isoDate) {
          normalizedValue = parsed.isoDate;
          formattedPreview = parsed.isoDate;
          if (parsed.wasModified) {
            status = 'converted';
            col.convertedCount++;
            convertedCells++;
            reason = parsed.reason;
          } else {
            status = 'unchanged';
            col.unchangedCount++;
            unchangedCells++;
          }
        } else {
          status = 'warning';
          col.warningCount++;
          warningCells++;
          warningRowIndices.add(rowIndex);
          normalizedValue = rawCell.displayText;
          formattedPreview = rawCell.displayText;
          reason = parsed.reason ?? 'Invalid date format';
        }
      } else {
        // Text (Keep as-is) — preserve exact string including leading zeros
        status = 'unchanged';
        col.unchangedCount++;
        unchangedCells++;
        normalizedValue = rawCell.displayText;
        formattedPreview = rawCell.displayText;
        if (isProtectedIdentifierString(rawCell.displayText)) {
          reason = 'Preserved as text (ID/barcode)';
        }
      }

      const cellResult: NormalizedCell = {
        rowIndex,
        colIndex,
        columnHeader: col.header,
        excelRef,
        originalDisplay: rawCell.displayText,
        originalType: rawCell.rawType,
        originalRawValue: rawCell.rawValue,
        originalNumFmt: rawCell.originalNumFmt,
        formula: rawCell.formula,
        normalizedValue,
        formattedPreview,
        status,
        reason,
        isPercent,
        decimalPlaces,
      };

      normRow.push(cellResult);
      diffEntries.push(cellResult);
    }

    normalizedRows.push(normRow);
  }

  const columns: ColumnAnalysis[] = colStats.map((c) => {
    const rawExcelSum = roundFloat(c.rawExcelSum);
    const normalizedSum = roundFloat(c.normalizedSum);
    return {
      colIndex: c.colIndex,
      header: c.header,
      excelCol: c.excelCol,
      detectedType: c.detectedType,
      override: c.override,
      effectiveType: c.effectiveType,
      detectionReason: c.detectionReason,
      nonEmptyCount: c.nonEmptyCount,
      convertedCount: c.convertedCount,
      unchangedCount: c.unchangedCount,
      warningCount: c.warningCount,
      rawExcelSum,
      normalizedSum,
      recoveredDelta: roundFloat(normalizedSum - rawExcelSum),
      alreadyNumericCount: c.alreadyNumericCount,
      isPercentColumn: c.nonEmptyCount > 0 && c.percentCount / c.nonEmptyCount >= 0.5,
      maxDecimalPlaces: Math.max(
        c.maxDecimalPlaces,
        countNumberFractionDigits(normalizedSum),
        countNumberFractionDigits(rawExcelSum)
      ),
    };
  });

  return {
    sheetName: sheet.name,
    totalRows,
    totalCols,
    totalCells: totalRows * totalCols,
    convertedCells,
    unchangedCells,
    warningCells,
    emptyCells,
    warningRowIndices,
    columns,
    rows: normalizedRows,
    diffEntries,
  };
}

function roundFloat(val: number): number {
  return Math.round((val + Number.EPSILON) * 1e6) / 1e6;
}

/** Generate clean Tab-Separated Values (TSV) ready to paste directly into Excel or Google Sheets */
export function generateTsv(
  result: SheetNormalizationResult,
  settings: NormalizationSettings
): string {
  const lines: string[] = [];

  const sanitizeTsvCell = (text: string): string => text.replace(/[\t\r\n]+/g, ' ');

  // Header row
  lines.push(result.columns.map((c) => sanitizeTsvCell(c.header)).join('\t'));

  // Data rows (use clean international numeric literals without currency symbols so Excel/Sheets parses them as true numbers)
  for (const row of result.rows) {
    const cells = row.map((cell, idx) => {
      if (cell.status === 'empty' || cell.normalizedValue === null) return '';
      const col = result.columns[idx];
      if (col.effectiveType === 'numeric' && typeof cell.normalizedValue === 'number') {
        if (settings.targetFormat === 'plain_numeric') {
          return String(cell.normalizedValue);
        }
        return formatNormalizedNumber(
          cell.normalizedValue,
          settings.targetFormat,
          settings.decimalFormat,
          Boolean(cell.isPercent),
          cell.decimalPlaces
        );
      }
      return sanitizeTsvCell(String(cell.normalizedValue));
    });
    lines.push(cells.join('\t'));
  }

  // Optional totals row using Excel formula syntax
  if (settings.includeTotalsRow && result.totalRows > 0) {
    const lastDataRow = result.totalRows + 1;
    const totalCells = result.columns.map((col, idx) => {
      if (idx === 0) return 'TOTAL';
      if (col.effectiveType === 'numeric' && !col.isPercentColumn) {
        return `=SUM(${col.excelCol}2:${col.excelCol}${lastDataRow})`;
      }
      return '';
    });
    lines.push(totalCells.join('\t'));
  }

  return lines.join('\n');
}
