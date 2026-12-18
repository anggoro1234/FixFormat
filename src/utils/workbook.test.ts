import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import { normalizeSheet } from './normalizer';
import { buildFormulaSafeWorkbook, createSampleIndonesianWorkbook } from './workbook';
import type { NormalizationSettings } from './types';

test('Sample Indonesian workbook builds valid formula-safe .xlsx preserving non-target sheets', () => {
  const sampleWb = createSampleIndonesianWorkbook();
  assert.deepEqual(sampleWb.sheetNames, ['Penjualan_Q1', 'Referensi_Cabang']);

  const settings: NormalizationSettings = {
    targetFormat: 'us_grouped',
    decimalFormat: 'two_decimals',
    includeTotalsRow: true,
    includeConversionLog: true,
    columnOverrides: {},
  };

  const sheet = sampleWb.sheets['Penjualan_Q1'];
  const result = normalizeSheet(sheet, settings);

  // Barcode EAN (col 1) must be protected text; Harga Satuan (col 5), Diskon (col 6), Total Net (col 7) numeric
  assert.equal(result.columns[1].effectiveType, 'text');
  assert.equal(result.columns[5].effectiveType, 'numeric');
  assert.equal(result.columns[6].effectiveType, 'numeric');
  assert.equal(result.columns[7].effectiveType, 'numeric');

  // Deliberate corrupt value 'Rp 1.250.000,xx' in row 7 (Excel row 9) triggers warning
  assert.equal(result.warningCells, 1);
  assert.equal(result.warningRowIndices.has(7), true);

  // Build exported workbook
  const outWb = buildFormulaSafeWorkbook(sampleWb, result, settings);
  assert.deepEqual(outWb.SheetNames, ['Penjualan_Q1', 'Referensi_Cabang', 'Conversion_Log']);

  const targetWs = outWb.Sheets['Penjualan_Q1'];

  // Barcode cell B2 must stay string type with leading zero intact
  assert.equal(targetWs['B2'].t, 's');
  assert.equal(targetWs['B2'].v, '0899123456789');
  assert.equal(targetWs['B2'].z, '@');

  // Harga Satuan cell F2 ('Rp 145.000,00') must be true numeric type 'n' with #,##0.00 format
  assert.equal(targetWs['F2'].t, 'n');
  assert.equal(targetWs['F2'].v, 145000);
  assert.equal(targetWs['F2'].z, '#,##0.00');

  // Negative accounting parentheses G2 ('(75.000,00)') must be -75000 true number
  assert.equal(targetWs['G2'].t, 'n');
  assert.equal(targetWs['G2'].v, -75000);

  // Totals row at Excel Row 14 (12 data rows + header + totals) must contain real SUM formula
  assert.equal(targetWs['A14'].v, 'TOTAL');
  assert.equal(targetWs['H14'].t, 'n');
  assert.equal(targetWs['H14'].f, 'SUM(H2:H13)');
  assert.equal(targetWs['H14'].v, result.columns[7].normalizedSum);

  // Non-target sheet 'Referensi_Cabang' must remain completely untouched
  const untouchedWs = outWb.Sheets['Referensi_Cabang'];
  assert.equal(untouchedWs['D2'].t, 's');
  assert.equal(untouchedWs['D2'].v, 'Rp 125.000.000,00');

  // Verify workbook serializes cleanly to binary buffer and round-trips through SheetJS
  const buf = XLSX.write(outWb, { type: 'buffer', bookType: 'xlsx' });
  const reread = XLSX.read(buf, { type: 'buffer' });
  assert.equal(reread.Sheets['Penjualan_Q1']['F2'].t, 'n');
  assert.equal(reread.Sheets['Penjualan_Q1']['F2'].v, 145000);
  assert.equal(reread.Sheets['Penjualan_Q1']['H14'].f, 'SUM(H2:H13)');
});
