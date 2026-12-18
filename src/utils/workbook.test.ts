import test from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import { normalizeSheet } from './normalizer';
import { decodeHtmlSpreadsheet, parseHtmlTablesPure } from './htmlTable';
import {
  buildFormulaSafeWorkbook,
  createSampleIndonesianWorkbook,
  extractParsedSheetFromWorksheet,
  parseSpreadsheetBuffer,
  sanitizeSheetName,
} from './workbook';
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

test('POS HTML-as-.xls export with omitted <tr> tags parses all rows and exports true SUM-ready numbers', () => {
  // Reproduces real POS web export where <tbody> omits opening <tr> tags before each row's <td>...</tr>
  const posHtml = `
    <html>
      <head><meta charset="utf-8"><style>table { border-collapse: collapse; }</style></head>
      <body>
        <table border="1">
          <thead>
            <tr>
              <th>No Strukr</th>
              <th>Kode / Nama Kasir</th>
              <th>Tanggal</th>
              <th>Total Struk</th>
              <th>Pembayaran</th>
              <th>Customer</th>
              <th>Action</th>
            </tr>
          </thead>
          <tbody>
            <td>A101-1101-025262</td>
            <td>1101 - PUDJI KARTINI</td>
            <td>17-12-2026 20:59:06</td>
            <td align="right">71,800.00</td>
            <td>EWALET</td>
            <td></td>
            <td><a href="detail?id=1">Show Detail</a></td>
            </tr>
            <td>A101-1101-025261</td>
            <td>1101 - PUDJI KARTINI</td>
            <td>17-12-2026 20:55:09</td>
            <td align="right">20,300.00</td>
            <td>CASH</td>
            <td></td>
            <td><a href="detail?id=2">Show Detail</a></td>
            </tr>
            <td>A101-1101-025258</td>
            <td>1101 - PUDJI KARTINI</td>
            <td>17-12-2026 20:42:35</td>
            <td align="right">106,900.01</td>
            <td>EWALET</td>
            <td></td>
            <td><a href="detail?id=3">Show Detail</a></td>
            </tr>
            <td>A101-1101-025256</td>
            <td>1101 - PUDJI KARTINI</td>
            <td>17-12-2026 20:29:24</td>
            <td align="right">239,275.41</td>
            <td>EWALET</td>
            <td></td>
            <td><a href="detail?id=4">Show Detail</a></td>
            </tr>
          </tbody>
        </table>
      </body>
    </html>
  `;

  const bytes = new TextEncoder().encode(posHtml);
  const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  const wbState = parseSpreadsheetBuffer(buffer, 'Laporan_Kasir [17/12/2026].xls', bytes.byteLength);

  assert.equal(wbState.sheetNames.length, 1);
  const sheet = wbState.sheets[wbState.sheetNames[0]];
  assert.deepEqual(sheet.headers, [
    'No Strukr',
    'Kode / Nama Kasir',
    'Tanggal',
    'Total Struk',
    'Pembayaran',
    'Customer',
    'Action',
  ]);
  assert.equal(sheet.rows.length, 4);
  assert.equal(sheet.rows[0][0].displayText, 'A101-1101-025262');
  assert.equal(sheet.rows[0][3].displayText, '71,800.00');
  assert.equal(sheet.rows[0][6].displayText, 'Show Detail');

  const settings: NormalizationSettings = {
    targetFormat: 'us_grouped',
    decimalFormat: 'two_decimals',
    includeTotalsRow: true,
    includeConversionLog: true,
    columnOverrides: {},
  };

  const result = normalizeSheet(sheet, settings);
  assert.equal(result.warningCells, 0);
  assert.equal(result.columns[0].effectiveType, 'text');
  assert.equal(result.columns[1].effectiveType, 'text');
  assert.equal(result.columns[2].effectiveType, 'date');
  assert.equal(result.columns[3].effectiveType, 'numeric');
  assert.equal(result.columns[3].normalizedSum, 438275.42);
  assert.equal(result.rows[0][2].normalizedValue, '2026-12-17 20:59:06');

  const outWb = buildFormulaSafeWorkbook(wbState, result, settings);
  const buf = XLSX.write(outWb, { type: 'buffer', bookType: 'xlsx' });
  const reread = XLSX.read(buf, { type: 'buffer', cellNF: true });
  const ws = reread.Sheets[wbState.sheetNames[0]];

  // Ensure rows are NOT flattened into Row 1
  assert.equal(ws['A1'].v, 'No Strukr');
  assert.equal(ws['G1'].v, 'Action');
  assert.equal(ws['H1'], undefined);

  // Ensure Total Struk cells are true Excel numbers ready for =SUM()
  assert.equal(ws['A2'].v, 'A101-1101-025262');
  assert.equal(ws['D2'].t, 'n');
  assert.equal(ws['D2'].v, 71800);
  assert.equal(ws['D4'].t, 'n');
  assert.equal(ws['D4'].v, 106900.01);
  assert.equal(ws['D5'].t, 'n');
  assert.equal(ws['D5'].v, 239275.41);
  assert.equal(ws['A6'].v, 'TOTAL');
  assert.equal(ws['D6'].f, 'SUM(D2:D5)');
  assert.equal(ws['D6'].v, 438275.42);
});

test('HTML table parser handles edge cases: missing <tr> in <thead>, unclosed <td>, colspan, truncated <table>, and binary rejection', () => {
  const trickyHtml = `
    <table>
      <thead><th>Kode</th><th>Produk</th><th>Harga</th></thead>
      <tbody>
        <tr><input type="hidden" value="1"><td>BRG-1<td>Kopi Gayo<td>Rp&nbsp;71.800,00
        <tr><td colspan="2">Subtotal</td><td>71.800,00</td></tr>
  `;
  const tables = parseHtmlTablesPure(trickyHtml);
  assert.equal(tables.length, 1);
  assert.deepEqual(tables[0][0], ['Kode', 'Produk', 'Harga']);
  assert.deepEqual(tables[0][1], ['BRG-1', 'Kopi Gayo', 'Rp 71.800,00']);
  assert.deepEqual(tables[0][2], ['Subtotal', '', '71.800,00']);

  // True binary .xlsx (ZIP) must return null from decodeHtmlSpreadsheet
  const sampleOut = XLSX.write(createSampleIndonesianWorkbook().originalWorkbook as XLSX.WorkBook, {
    type: 'array',
    bookType: 'xlsx',
  }) as ArrayBuffer;
  assert.equal(decodeHtmlSpreadsheet(sampleOut), null);

  // Sheet name sanitizer removes forbidden Excel characters
  assert.equal(sanitizeSheetName('Laporan [17/12/2026]?:*'), 'Laporan 17 12 2026');
});

test('extractParsedSheetFromWorksheet skips empty top rows and trims empty trailing columns', () => {
  const ws: XLSX.WorkSheet = {
    A2: { t: 's', v: 'Item', w: 'Item' },
    B2: { t: 's', v: 'Total', w: 'Total' },
    A3: { t: 's', v: 'Kopi', w: 'Kopi' },
    B3: { t: 's', v: '71,800.00', w: '71,800.00' },
    '!ref': 'A1:D4',
  };
  const parsed = extractParsedSheetFromWorksheet(ws, 'Sheet1');
  assert.deepEqual(parsed.headers, ['Item', 'Total']);
  assert.equal(parsed.rows.length, 1);
  assert.equal(parsed.rows[0][1].displayText, '71,800.00');
});
