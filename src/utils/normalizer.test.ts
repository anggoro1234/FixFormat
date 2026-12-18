import test from 'node:test';
import assert from 'node:assert/strict';
import {
  detectCsvDelimiter,
  detectColumnType,
  formatNormalizedNumber,
  generateTsv,
  isProtectedIdentifierString,
  normalizeSheet,
  parseCsvToSheet,
  parseLocaleDate,
  parseLocaleNumber,
} from './normalizer';
import type { NormalizationSettings, ParsedSheet } from './types';

test('parseLocaleNumber handles Indonesian currency, NBSP, thousands and decimals', () => {
  assert.equal(parseLocaleNumber('1.250.000,50').value, 1250000.5);
  assert.equal(parseLocaleNumber('1.250.000').value, 1250000);
  assert.equal(parseLocaleNumber('45.000').value, 45000);
  assert.equal(parseLocaleNumber('12,50').value, 12.5);
  assert.equal(parseLocaleNumber('0,75').value, 0.75);
  assert.equal(parseLocaleNumber('0.25').value, 0.25);
  assert.equal(parseLocaleNumber('Rp 1.250.000').value, 1250000);
  assert.equal(parseLocaleNumber('Rp\u00A01.250.000,50').value, 1250000.5);
  assert.equal(parseLocaleNumber('IDR 2.500.000,00').value, 2500000);
  assert.equal(parseLocaleNumber('Rp. 68.500').value, 68500);
  assert.equal(parseLocaleNumber('Rp -').value, 0);
});

test('parseLocaleNumber handles all negative number conventions', () => {
  assert.equal(parseLocaleNumber('-1.250.000,50').value, -1250000.5);
  assert.equal(parseLocaleNumber('(1.250.000,50)').value, -1250000.5);
  assert.equal(parseLocaleNumber('1.250.000,50-').value, -1250000.5);
  assert.equal(parseLocaleNumber('Rp (450.000,00)').value, -450000);
  assert.equal(parseLocaleNumber('(Rp 450.000,00)').value, -450000);
  assert.equal(parseLocaleNumber('-Rp 110.000,00').value, -110000);
  assert.equal(parseLocaleNumber('−35.000,25').value, -35000.25);
});

test('parseLocaleNumber handles US formatted strings and percentages', () => {
  assert.equal(parseLocaleNumber('1,250,000.50').value, 1250000.5);
  assert.equal(parseLocaleNumber('1,250,000').value, 1250000);
  assert.equal(parseLocaleNumber('1,250', { prefersUs: true }).value, 1250);
  const pct = parseLocaleNumber('24,5%');
  assert.equal(pct.ok, true);
  assert.equal(pct.isPercent, true);
  assert.equal(pct.value, 0.245);
});

test('parseLocaleNumber flags malformed strings as failures instead of silently misparsing', () => {
  assert.equal(parseLocaleNumber('Rp 1.250.000,xx').ok, false);
  assert.equal(parseLocaleNumber('Pending').ok, false);
  assert.equal(parseLocaleNumber('1.25.00,50').ok, false);
  assert.equal(parseLocaleNumber('N/A').ok, false);
});

test('isProtectedIdentifierString protects barcodes, leading zeros, and phone numbers', () => {
  assert.equal(isProtectedIdentifierString('0899123456789'), true);
  assert.equal(isProtectedIdentifierString('8991234567890'), true);
  assert.equal(isProtectedIdentifierString('00142'), true);
  assert.equal(isProtectedIdentifierString('021-7894512'), true);
  assert.equal(isProtectedIdentifierString('1250000'), false);
  assert.equal(isProtectedIdentifierString('1.250.000,50'), false);
});

test('detectCsvDelimiter and parseCsvToSheet handle semicolon, comma, and tab CSVs', () => {
  const semiCsv = 'Kode;Nama;Harga\n001;"Kopi; Gayo";Rp 145.000,50\n002;"Teh Hijau";Rp 68.500,00';
  assert.equal(detectCsvDelimiter(semiCsv), ';');
  const parsed = parseCsvToSheet(semiCsv, 'Sales', 'auto');
  assert.equal(parsed.detectedDelimiter, ';');
  assert.deepEqual(parsed.sheet.headers, ['Kode', 'Nama', 'Harga']);
  assert.equal(parsed.sheet.rows.length, 2);
  assert.equal(parsed.sheet.rows[0][1].displayText, 'Kopi; Gayo');
  assert.equal(parsed.sheet.rows[0][2].displayText, 'Rp 145.000,50');

  const tabCsv = 'ID\tAmount\nA1\t1.000,00\nA2\t2.500,50';
  assert.equal(detectCsvDelimiter(tabCsv), '\t');
});

test('parseLocaleDate converts Indonesian dates to ISO YYYY-MM-DD', () => {
  assert.equal(parseLocaleDate('17/08/2026').isoDate, '2026-08-17');
  assert.equal(parseLocaleDate('15 Agu 2026').isoDate, '2026-08-15');
  assert.equal(parseLocaleDate('03 Mei 2026').isoDate, '2026-05-03');
  assert.equal(parseLocaleDate('2026-01-10').isoDate, '2026-01-10');
  assert.equal(parseLocaleDate('invalid-date').ok, false);
});

test('normalizeSheet calculates accurate SUM deltas, respects overrides, and generates TSV', () => {
  const sheet: ParsedSheet = {
    name: 'Test',
    headers: ['Barcode', 'Harga', 'Diskon'],
    rows: [
      [
        { rawValue: '0899123456789', displayText: '0899123456789', rawType: 'string' },
        { rawValue: 'Rp 1.000.000,50', displayText: 'Rp 1.000.000,50', rawType: 'string' },
        { rawValue: '(50.000,50)', displayText: '(50.000,50)', rawType: 'string' },
      ],
      [
        { rawValue: '0899999999999', displayText: '0899999999999', rawType: 'string' },
        { rawValue: 500000, displayText: '500000', rawType: 'number' },
        { rawValue: 'BAD_VALUE', displayText: 'BAD_VALUE', rawType: 'string' },
      ],
    ],
  };

  const settings: NormalizationSettings = {
    targetFormat: 'us_grouped',
    decimalFormat: 'two_decimals',
    includeTotalsRow: true,
    includeConversionLog: true,
    columnOverrides: {},
  };

  const res = normalizeSheet(sheet, settings);
  assert.equal(res.columns[0].effectiveType, 'text');
  assert.equal(res.columns[1].effectiveType, 'numeric');
  assert.equal(res.columns[1].rawExcelSum, 500000);
  assert.equal(res.columns[1].normalizedSum, 1500000.5);
  assert.equal(res.columns[1].recoveredDelta, 1000000.5);

  // Override column 2 (Diskon) to numeric -> BAD_VALUE triggers warning
  const resWithOverride = normalizeSheet(sheet, {
    ...settings,
    columnOverrides: { 2: 'numeric' },
  });
  assert.equal(resWithOverride.warningCells, 1);
  assert.equal(resWithOverride.warningRowIndices.has(1), true);
  assert.equal(resWithOverride.columns[2].normalizedSum, -50000.5);

  // Format check
  assert.equal(formatNormalizedNumber(1250000.5, 'us_grouped', 'two_decimals'), '1,250,000.50');
  assert.equal(formatNormalizedNumber(1250000.5, 'plain_numeric', 'two_decimals'), '1250000.50');
  assert.equal(formatNormalizedNumber(1250000.5, 'us_grouped', 'whole_number'), '1,250,001');

  // TSV output check
  const tsv = generateTsv(res, settings);
  assert.ok(tsv.includes('0899123456789\t1,000,000.50'));
  assert.ok(tsv.includes('=SUM(B2:B3)'));
});

test('detectColumnType does not misclassify "Nominal" as a text ID column', () => {
  const { detectedType } = detectColumnType('Nominal Transfer', [
    { rawValue: 'Rp 1.500.000', displayText: 'Rp 1.500.000', rawType: 'string' },
    { rawValue: 'Rp 2.250.000', displayText: 'Rp 2.250.000', rawType: 'string' },
  ]);
  assert.equal(detectedType, 'numeric');
});

test('parseLocaleNumber handles leading Excel apostrophes, currency US thousands, and numeric dash zero', () => {
  assert.equal(parseLocaleNumber("'71,800.00").value, 71800);
  assert.equal(parseLocaleNumber("'1.250.000,50").value, 1250000.5);
  assert.equal(parseLocaleNumber('Rp 71,800').value, 71800);
  assert.equal(parseLocaleNumber('IDR 50,000').value, 50000);
  assert.equal(parseLocaleNumber('-', { allowDashZero: true }).value, 0);
  assert.equal(parseLocaleNumber('-').ok, false);
});

test('parseLocaleDate preserves timestamps in Indonesian and ISO date-time strings', () => {
  assert.equal(parseLocaleDate('17-12-2026 20:59:06').isoDate, '2026-12-17 20:59:06');
  assert.equal(parseLocaleDate('17/12/2026 08:30').isoDate, '2026-12-17 08:30');
  assert.equal(parseLocaleDate('2026-12-17 20:59:06').isoDate, '2026-12-17 20:59:06');
  assert.equal(parseLocaleDate('17 Des 2026 20:59:06').isoDate, '2026-12-17 20:59:06');
});

test('detectColumnType handles US comma-thousands amounts without decimals and monetary+ID headers', () => {
  const usAmounts = detectColumnType('Total Struk', [
    { rawValue: '71,800', displayText: '71,800', rawType: 'string' },
    { rawValue: '20,300', displayText: '20,300', rawType: 'string' },
    { rawValue: '9,000', displayText: '9,000', rawType: 'string' },
  ]);
  assert.equal(usAmounts.detectedType, 'numeric');
  assert.equal(usAmounts.hint.prefersUs, true);
  assert.equal(parseLocaleNumber('71,800', usAmounts.hint).value, 71800);

  const totalInvoice = detectColumnType('Total Invoice', [
    { rawValue: '71,800.00', displayText: '71,800.00', rawType: 'string' },
    { rawValue: '20,300.00', displayText: '20,300.00', rawType: 'string' },
  ]);
  assert.equal(totalInvoice.detectedType, 'numeric');

  const noStruk = detectColumnType('No Struk', [
    { rawValue: '1001', displayText: '1001', rawType: 'string' },
    { rawValue: '1002', displayText: '1002', rawType: 'string' },
  ]);
  assert.equal(noStruk.detectedType, 'text');
});
