import * as XLSX from 'xlsx';
import { decodeHtmlSpreadsheet, parseHtmlTables } from './htmlTable';
import { getExcelNumFmt, indexToExcelCol, parseCsvToSheet } from './normalizer';
import type {
  CsvDelimiter,
  NormalizationSettings,
  ParsedSheet,
  RawCell,
  SheetNormalizationResult,
  WorkbookState,
} from './types';

/** Sanitize a worksheet name to satisfy Excel's 31-char and forbidden-char rules */
export function sanitizeSheetName(name: string, fallback = 'Sheet1'): string {
  const cleaned = name
    .replace(/[:\\/?*[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31)
    .trim();
  return cleaned || fallback;
}

/** Build a ParsedSheet and corresponding SheetJS WorkSheet from a 2D string matrix */
export function matrixToParsedSheetAndWorkSheet(
  matrix: string[][],
  sheetName: string
): { parsedSheet: ParsedSheet; workSheet: XLSX.WorkSheet } {
  if (matrix.length === 0) {
    return {
      parsedSheet: { name: sheetName, headers: [], rows: [] },
      workSheet: {},
    };
  }

  const maxCols = Math.max(...matrix.map((r) => r.length));
  const rawHeaderRow = matrix[0] ?? [];
  const headers = Array.from({ length: maxCols }, (_, idx) => {
    const val = (rawHeaderRow[idx] ?? '').trim();
    return val || `Column ${indexToExcelCol(idx)}`;
  });

  const rows: RawCell[][] = [];
  for (let r = 1; r < matrix.length; r++) {
    const srcRow = matrix[r] ?? [];
    let hasAnyValue = false;
    const rowCells: RawCell[] = Array.from({ length: maxCols }, (_, c) => {
      const val = (srcRow[c] ?? '').trim();
      if (val === '') {
        return { rawValue: null, displayText: '', rawType: 'empty' };
      }
      hasAnyValue = true;
      return { rawValue: val, displayText: val, rawType: 'string' };
    });
    if (hasAnyValue) {
      rows.push(rowCells);
    }
  }

  // Also construct an in-memory SheetJS worksheet so non-target sheets can be exported intact
  const ws: XLSX.WorkSheet = {};
  const allRows = [headers, ...rows.map((r) => r.map((cell) => cell.displayText))];
  allRows.forEach((row, r) => {
    row.forEach((val, c) => {
      if (val === '') return;
      const addr = XLSX.utils.encode_cell({ r, c });
      ws[addr] = { t: 's', v: val, w: val };
    });
  });
  ws['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: Math.max(0, allRows.length - 1), c: Math.max(0, maxCols - 1) },
  });

  return {
    parsedSheet: { name: sheetName, headers, rows },
    workSheet: ws,
  };
}

/** Read an ArrayBuffer of a spreadsheet (.xlsx, .xls, HTML-as-.xls) into WorkbookState */
export function parseSpreadsheetBuffer(
  buffer: ArrayBuffer,
  fileName: string,
  fileSize: number
): WorkbookState {
  const lower = fileName.toLowerCase();
  const baseName = sanitizeSheetName(fileName.replace(/\.[^.]+$/, '') || 'Sheet1');

  // Detect HTML-formatted Excel exports (common in web POS/ERP .xls downloads) BEFORE SheetJS
  // because SheetJS's regex HTML parser collapses rows when <tr> tags are omitted or irregular.
  const htmlText = decodeHtmlSpreadsheet(buffer);
  if (htmlText !== null) {
    const parsedTables = parseHtmlTables(htmlText, baseName);
    if (parsedTables.length > 0) {
      // If multiple tables exist and the first is just a tiny header banner, prioritize the main data table
      if (parsedTables.length > 1 && parsedTables[0].matrix.length <= 2) {
        let bestIdx = 0;
        let bestArea = parsedTables[0].matrix.length * (parsedTables[0].matrix[0]?.length ?? 0);
        for (let i = 1; i < parsedTables.length; i++) {
          const area = parsedTables[i].matrix.length * (parsedTables[i].matrix[0]?.length ?? 0);
          if (parsedTables[i].matrix.length > 2 && area > bestArea) {
            bestArea = area;
            bestIdx = i;
          }
        }
        if (bestIdx !== 0) {
          const [primary] = parsedTables.splice(bestIdx, 1);
          parsedTables.unshift(primary);
        }
      }

      const wb = XLSX.utils.book_new();
      const sheetNames: string[] = [];
      const sheets: Record<string, ParsedSheet> = {};

      parsedTables.forEach((tbl, idx) => {
        const rawSheetName = idx === 0 ? baseName : `Table_${idx + 1}`;
        let uniqueName = sanitizeSheetName(rawSheetName, `Sheet${idx + 1}`);
        let suffix = 2;
        while (sheetNames.includes(uniqueName)) {
          uniqueName = sanitizeSheetName(`${rawSheetName.slice(0, 27)}_${suffix++}`);
        }
        const { parsedSheet, workSheet } = matrixToParsedSheetAndWorkSheet(tbl.matrix, uniqueName);
        sheetNames.push(uniqueName);
        sheets[uniqueName] = parsedSheet;
        XLSX.utils.book_append_sheet(wb, workSheet, uniqueName);
      });

      return {
        fileName,
        fileSize,
        fileType: lower.endsWith('.xlsx') ? 'xlsx' : 'xls',
        isSample: false,
        originalWorkbook: wb,
        sheetNames,
        sheets,
      };
    }
  }

  const workbook = XLSX.read(buffer, {
    type: 'array',
    raw: true,
    cellDates: false,
    cellNF: true,
    cellText: true,
  });

  const sheets: Record<string, ParsedSheet> = {};
  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    sheets[sheetName] = extractParsedSheetFromWorksheet(ws, sheetName);
  }

  return {
    fileName,
    fileSize,
    fileType: lower.endsWith('.xls') ? 'xls' : 'xlsx',
    isSample: false,
    originalWorkbook: workbook,
    sheetNames: [...workbook.SheetNames],
    sheets,
  };
}

/** Read an uploaded File (.xlsx, .xls, .csv, .html) completely client-side into WorkbookState */
export async function readSpreadsheetFile(
  file: File,
  csvDelimiter: CsvDelimiter = 'auto'
): Promise<WorkbookState> {
  const lower = file.name.toLowerCase();

  if (lower.endsWith('.csv') || lower.endsWith('.tsv') || lower.endsWith('.txt')) {
    const text = await file.text();
    const safeSheetName = sanitizeSheetName(file.name.replace(/\.[^.]+$/, '') || 'Sheet1');
    const { sheet, detectedDelimiter } = parseCsvToSheet(text, safeSheetName, csvDelimiter);

    return {
      fileName: file.name,
      fileSize: file.size,
      fileType: 'csv',
      isSample: false,
      rawCsvText: text,
      detectedDelimiter,
      sheetNames: [safeSheetName],
      sheets: { [safeSheetName]: sheet },
    };
  }

  const buffer = await file.arrayBuffer();
  return parseSpreadsheetBuffer(buffer, file.name, file.size);
}

/** Extract a ParsedSheet from a SheetJS worksheet while retaining exact cell types (true number vs text string) */
export function extractParsedSheetFromWorksheet(ws: XLSX.WorkSheet, name: string): ParsedSheet {
  const ref = ws['!ref'];
  if (!ref) {
    return { name, headers: [], rows: [] };
  }

  const range = XLSX.utils.decode_range(ref);
  const colCount = range.e.c - range.s.c + 1;
  const rowCount = range.e.r - range.s.r + 1;

  if (rowCount === 0 || colCount === 0) {
    return { name, headers: [], rows: [] };
  }

  // Locate the first non-empty row as the header row (avoids blank top rows breaking headers)
  let headerRow = range.s.r;
  let foundHeaderRow = false;
  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell && cell.v !== undefined && cell.v !== null && cell.t !== 'z') {
        const text = String(cell.w ?? cell.v ?? '').trim();
        if (text !== '') {
          headerRow = r;
          foundHeaderRow = true;
          break;
        }
      }
    }
    if (foundHeaderRow) break;
  }

  if (!foundHeaderRow) {
    return { name, headers: [], rows: [] };
  }

  const rawHeaders: string[] = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r: headerRow, c });
    const cell = ws[addr];
    const headerText = cell ? String(cell.w ?? cell.v ?? '').trim() : '';
    rawHeaders.push(headerText);
  }

  const rows: RawCell[][] = [];
  for (let r = headerRow + 1; r <= range.e.r; r++) {
    const rowCells: RawCell[] = [];
    let hasAnyValue = false;

    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (!cell || cell.v === undefined || cell.v === null || cell.t === 'z') {
        rowCells.push({ rawValue: null, displayText: '', rawType: 'empty' });
        continue;
      }

      const cellFormula = typeof cell.f === 'string' && cell.f.trim() !== '' ? cell.f : undefined;
      const cellNumFmt = typeof cell.z === 'string' && cell.z.trim() !== '' ? cell.z : undefined;

      if (cell.t === 'n') {
        const numVal = Number(cell.v);
        const display = cell.w ?? String(numVal);
        // Check if Excel cell has a date number format
        const numFmt = cellNumFmt ?? '';
        const isDateFmt = /[dmy]/i.test(numFmt) && !/[#0]/.test(numFmt.replace(/[dmy]/gi, ''));
        if (isDateFmt) {
          hasAnyValue = true;
          rowCells.push({
            rawValue: numVal,
            displayText: display,
            rawType: 'date',
            originalNumFmt: cellNumFmt,
            formula: cellFormula,
          });
        } else {
          hasAnyValue = true;
          rowCells.push({
            rawValue: numVal,
            displayText: display,
            rawType: 'number',
            originalNumFmt: cellNumFmt,
            formula: cellFormula,
          });
        }
      } else if (cell.t === 'd' && cell.v instanceof Date) {
        hasAnyValue = true;
        rowCells.push({
          rawValue: cell.v,
          displayText: cell.w ?? cell.v.toISOString().slice(0, 10),
          rawType: 'date',
          originalNumFmt: cellNumFmt,
          formula: cellFormula,
        });
      } else if (cell.t === 'b') {
        hasAnyValue = true;
        rowCells.push({
          rawValue: Boolean(cell.v),
          displayText: String(cell.v),
          rawType: 'boolean',
          formula: cellFormula,
        });
      } else {
        const strVal = String(cell.v);
        if (strVal.trim() !== '') hasAnyValue = true;
        rowCells.push({
          rawValue: strVal,
          displayText: strVal,
          rawType: strVal.trim() === '' ? 'empty' : 'string',
          originalNumFmt: cellNumFmt,
          formula: cellFormula,
        });
      }
    }

    if (hasAnyValue) {
      rows.push(rowCells);
    }
  }

  // Trim completely empty trailing columns (where both header and all rows are empty)
  let effectiveColCount = rawHeaders.length;
  while (
    effectiveColCount > 0 &&
    rawHeaders[effectiveColCount - 1] === '' &&
    rows.every((row) => row[effectiveColCount - 1]?.rawType === 'empty')
  ) {
    effectiveColCount--;
  }

  const headers = rawHeaders
    .slice(0, effectiveColCount)
    .map((h, idx) => h || `Column ${indexToExcelCol(idx)}`);
  const trimmedRows =
    effectiveColCount < rawHeaders.length
      ? rows.map((row) => row.slice(0, effectiveColCount))
      : rows;

  return { name, headers, rows: trimmedRows };
}

/**
 * Create a realistic multi-sheet Indonesian business workbook for instant browser testing.
 * Includes Rp/IDR prefixes, NBSP, dot-thousands & comma-decimals, parentheses & trailing-minus negatives,
 * 13-digit EAN barcodes with leading zeros, mixed true-number & text rows, Indonesian dates,
 * a deliberate corrupt cell for warning inspection, and a second reference sheet preserved untouched.
 */
export function createSampleIndonesianWorkbook(): WorkbookState {
  const wb = XLSX.utils.book_new();

  // Sheet 1: Penjualan_Q1 (Main transactional sheet with tricky Indonesian locale strings)
  const mainHeaders = [
    'Tanggal',
    'Barcode EAN',
    'Kode SKU',
    'Nama Produk',
    'Qty',
    'Harga Satuan',
    'Diskon / Retur',
    'Total Net (IDR)',
    'Margin (%)',
  ];

  const mainData: Array<Array<string | number>> = [
    ['05/01/2026', '0899123456789', 'BRG-00142', 'Kopi Arabika Gayo 500g', '12', 'Rp 145.000,00', '(75.000,00)', 'Rp\u00A01.665.000,00', '24,5%'],
    ['08/01/2026', '0899876543210', 'BRG-00219', 'Teh Hijau Premium Bandung', '25', 'Rp. 68.500', '125.000,50-', '1.587.499,50', '31,2%'],
    ['12 Jan 2026', '0899001122334', 'BRG-00305', 'Minyak Kelapa Murni VCO 1L', '8', 'IDR 215.000,50', '-50.000,00', '1.670.004,00', '18,75%'],
    ['15/01/2026', '0899554433221', 'BRG-00412', 'Madu Hutan Sumbawa 750ml', 10, 320000, 0, 3200000, '28,0%'],
    ['19/01/2026', '0899443322110', 'BRG-00508', 'Gula Aren Organik 1kg', '40', 'Rp 45.000', 'Rp (120.000,00)', 'Rp 1.680.000,00', '22,5%'],
    ['24/01/2026', '0899778899001', 'BRG-00633', 'Cokelat Kakao Flores 250g', '15', 'Rp\u00A092.500,50', 'Rp -', '1.387.507,50', '35,0%'],
    ['02/02/2026', '0899112233445', 'BRG-00718', 'Kacang Mede Wonogiri 500g', '18', '165.000', '(95.500,25)', '2.874.499,75', '26,4%'],
    ['09 Feb 2026', '0899665544332', 'BRG-00821', 'Beras Merah Organik 5kg', '30', 'Rp 118.000,00', 'Rp 1.250.000,xx', '3.540.000,00', '19,8%'],
    ['14/02/2026', '0899332211009', 'BRG-00944', 'Rempah Kayu Manis Kerinci', '22', 'Rp 54.250,50', '42.500,00-', '1.151.011,00', '41,0%'],
    ['21/02/2026', '0899223344556', 'BRG-01015', 'Saus Sambal Roa Manado', '50', '38.500', '-Rp 110.000,00', 'IDR 1.815.000,00', '29,5%'],
    ['03/03/2026', '0899998877665', 'BRG-01102', 'Keripik Tempe Malang Pack', '60', 'Rp 24.500', '(60.000,00)', '1.410.000,00', '33,2%'],
    ['11 Mar 2026', '0899009988776', 'BRG-01240', 'Sirup Markisa Medan 1L', '14', 'Rp 87.500,00', '−35.000,00', '1.190.000,00', '27,0%'],
  ];

  // Build Sheet 1 manually so strings stay 's' and native numbers stay 'n'
  const ws1: XLSX.WorkSheet = {};
  const allRows1 = [mainHeaders, ...mainData];
  allRows1.forEach((row, r) => {
    row.forEach((val, c) => {
      const addr = XLSX.utils.encode_cell({ r, c });
      if (typeof val === 'number') {
        ws1[addr] = { t: 'n', v: val, w: String(val) };
      } else {
        ws1[addr] = { t: 's', v: val, w: val };
      }
    });
  });
  ws1['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: allRows1.length - 1, c: mainHeaders.length - 1 },
  });
  XLSX.utils.book_append_sheet(wb, ws1, 'Penjualan_Q1');

  // Sheet 2: Referensi_Cabang (Second sheet to verify sheet switching & non-target sheet preservation)
  const branchHeaders = ['Kode Cabang', 'Nama Cabang', 'Telepon', 'Target Bulanan (IDR)', 'Realisasi (IDR)'];
  const branchData: Array<Array<string | number>> = [
    ['001', 'Jakarta Selatan', '021-7894512', 'Rp 125.000.000,00', 'Rp 134.500.000,50'],
    ['002', 'Bandung Dago', '022-4231908', 'Rp 85.000.000,00', 'Rp 81.250.000,00'],
    ['003', 'Surabaya Barat', '031-5678234', 'Rp 98.500.000,00', 'Rp 104.750.500,00'],
    ['004', 'Medan Polonia', '061-4512098', 'Rp 62.000.000,00', 'Rp 59.800.250,00'],
  ];

  const ws2: XLSX.WorkSheet = {};
  const allRows2 = [branchHeaders, ...branchData];
  allRows2.forEach((row, r) => {
    row.forEach((val, c) => {
      const addr = XLSX.utils.encode_cell({ r, c });
      ws2[addr] = { t: 's', v: String(val), w: String(val) };
    });
  });
  ws2['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: allRows2.length - 1, c: branchHeaders.length - 1 },
  });
  XLSX.utils.book_append_sheet(wb, ws2, 'Referensi_Cabang');

  return {
    fileName: 'Laporan_Penjualan_ID_Q1.xlsx',
    fileSize: 18432,
    fileType: 'xlsx',
    isSample: true,
    originalWorkbook: wb,
    sheetNames: ['Penjualan_Q1', 'Referensi_Cabang'],
    sheets: {
      Penjualan_Q1: extractParsedSheetFromWorksheet(ws1, 'Penjualan_Q1'),
      Referensi_Cabang: extractParsedSheetFromWorksheet(ws2, 'Referensi_Cabang'),
    },
  };
}

/**
 * Build a formula-safe SheetJS WorkBook ready for download.
 * - Preserves all non-target sheets from the original workbook untouched.
 * - Writes true numeric cells (`t: 'n'`) with international `z` format (`#,##0.00`, `#,##0`, `0.00`, `0`).
 * - Forces Text/ID columns to `t: 's'` with `z: '@'` so barcodes & leading zeros are never corrupted.
 * - Optionally appends a TOTAL row using real Excel `=SUM(...)` formulas.
 * - Optionally appends a `Conversion_Log` sheet detailing summary stats and every conversion/warning.
 */
export function buildFormulaSafeWorkbook(
  workbookState: WorkbookState,
  result: SheetNormalizationResult,
  settings: NormalizationSettings
): XLSX.WorkBook {
  const outWb = XLSX.utils.book_new();

  // Build normalized worksheet for target sheet
  const targetWs = buildNormalizedWorksheet(result, settings);

  // Preserve original sheet ordering & leave non-target sheets untouched
  const origWb = workbookState.originalWorkbook as XLSX.WorkBook | undefined;

  for (const name of workbookState.sheetNames) {
    if (name === result.sheetName) {
      XLSX.utils.book_append_sheet(outWb, targetWs, name);
    } else if (origWb && origWb.Sheets[name]) {
      // Shallow clone the untouched worksheet so we never mutate in-memory original
      const untouchedClone: XLSX.WorkSheet = { ...origWb.Sheets[name] };
      XLSX.utils.book_append_sheet(outWb, untouchedClone, name);
    }
  }

  // Optional Conversion_Log sheet
  if (settings.includeConversionLog) {
    const logSheetName = outWb.SheetNames.includes('Conversion_Log')
      ? 'AngkaFix_Log'
      : 'Conversion_Log';
    const logWs = buildConversionLogWorksheet(workbookState, result, settings);
    XLSX.utils.book_append_sheet(outWb, logWs, logSheetName);
  }

  return outWb;
}

function buildNormalizedWorksheet(
  result: SheetNormalizationResult,
  settings: NormalizationSettings
): XLSX.WorkSheet {
  const ws: XLSX.WorkSheet = {};
  const colWidths: number[] = result.columns.map((c) => Math.max(c.header.length + 4, 12));

  // Row 0 (Excel Row 1): Headers intact
  result.columns.forEach((col, c) => {
    const addr = XLSX.utils.encode_cell({ r: 0, c });
    ws[addr] = { t: 's', v: col.header };
  });

  // Data rows (Excel Rows 2..N+1)
  result.rows.forEach((row, rIdx) => {
    const excelRowIdx = rIdx + 1;
    row.forEach((cell, cIdx) => {
      const addr = XLSX.utils.encode_cell({ r: excelRowIdx, c: cIdx });
      const col = result.columns[cIdx];

      if (cell.status === 'empty' || cell.normalizedValue === null) {
        return;
      }

      if (col.effectiveType === 'numeric' && typeof cell.normalizedValue === 'number') {
        const numFmt = getExcelNumFmt(
          settings.targetFormat,
          settings.decimalFormat,
          Boolean(cell.isPercent),
          cell.decimalPlaces
        );
        const outCell: XLSX.CellObject = {
          t: 'n',
          v: cell.normalizedValue,
          z: numFmt,
        };
        if (cell.formula) {
          outCell.f = cell.formula;
        }
        ws[addr] = outCell;
        colWidths[cIdx] = Math.max(colWidths[cIdx], cell.formattedPreview.length + 4);
      } else if (
        col.effectiveType === 'text' &&
        cell.originalType === 'date' &&
        typeof cell.originalRawValue === 'number'
      ) {
        // Preserve native Excel serial date cells completely untouched
        const outCell: XLSX.CellObject = {
          t: 'n',
          v: cell.originalRawValue,
          z: cell.originalNumFmt || 'dd-mm-yyyy',
        };
        if (cell.formula) {
          outCell.f = cell.formula;
        }
        ws[addr] = outCell;
        colWidths[cIdx] = Math.max(colWidths[cIdx], cell.originalDisplay.length + 3);
      } else if (col.effectiveType === 'text') {
        const strVal = String(cell.normalizedValue);
        const outCell: XLSX.CellObject = {
          t: 's',
          v: strVal,
          z: '@',
        };
        if (cell.formula) {
          outCell.f = cell.formula;
        }
        ws[addr] = outCell;
        colWidths[cIdx] = Math.max(colWidths[cIdx], strVal.length + 3);
      } else {
        // Explicit Date (ISO string) override or warning fallback text
        const strVal = String(cell.normalizedValue);
        const outCell: XLSX.CellObject = {
          t: 's',
          v: strVal,
        };
        if (cell.formula) {
          outCell.f = cell.formula;
        }
        ws[addr] = outCell;
        colWidths[cIdx] = Math.max(colWidths[cIdx], strVal.length + 3);
      }
    });
  });

  let lastRowIndex = result.totalRows;

  // Optional Summary / Totals Row using true Excel formulas (=SUM(F2:F13))
  if (settings.includeTotalsRow && result.totalRows > 0) {
    const totalRowIdx = result.totalRows + 1; // 0-based
    const lastDataExcelRow = result.totalRows + 1; // 1-based Excel row number

    result.columns.forEach((col, cIdx) => {
      const addr = XLSX.utils.encode_cell({ r: totalRowIdx, c: cIdx });
      if (cIdx === 0) {
        ws[addr] = { t: 's', v: 'TOTAL' };
      } else if (col.effectiveType === 'numeric' && !col.isPercentColumn) {
        const numFmt = getExcelNumFmt(
          settings.targetFormat,
          settings.decimalFormat,
          false,
          col.maxDecimalPlaces
        );
        ws[addr] = {
          t: 'n',
          f: `SUM(${col.excelCol}2:${col.excelCol}${lastDataExcelRow})`,
          v: col.normalizedSum,
          z: numFmt,
        };
        colWidths[cIdx] = Math.max(colWidths[cIdx], String(col.normalizedSum).length + 6);
      }
    });
    lastRowIndex = totalRowIdx;
  }

  ws['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: Math.max(0, lastRowIndex), c: Math.max(0, result.totalCols - 1) },
  });

  ws['!cols'] = colWidths.map((w) => ({ wch: Math.min(w, 42) }));

  return ws;
}

function buildConversionLogWorksheet(
  workbookState: WorkbookState,
  result: SheetNormalizationResult,
  settings: NormalizationSettings
): XLSX.WorkSheet {
  const numFmt = getExcelNumFmt(settings.targetFormat, settings.decimalFormat, false);
  const aoa: Array<Array<string | number>> = [
    ['AngkaFix Conversion Log'],
    ['Generated At (UTC)', new Date().toISOString()],
    ['Source File', workbookState.fileName],
    ['Target Sheet', result.sheetName],
    ['Target Number Format', numFmt],
    ['Total Data Rows', result.totalRows],
    ['Converted Cells', result.convertedCells],
    ['Unchanged Cells', result.unchangedCells],
    ['Warnings / Failed Parses', result.warningCells],
    [],
    ['Column Summary'],
    ['Excel Col', 'Header', 'Mode', 'Converted', 'Warnings', 'Raw Excel SUM', 'Normalized SUM', 'Recovered Delta'],
  ];

  for (const col of result.columns) {
    aoa.push([
      col.excelCol,
      col.header,
      col.effectiveType.toUpperCase(),
      col.convertedCount,
      col.warningCount,
      col.effectiveType === 'numeric' ? col.rawExcelSum : '-',
      col.effectiveType === 'numeric' ? col.normalizedSum : '-',
      col.effectiveType === 'numeric' ? col.recoveredDelta : '-',
    ]);
  }

  aoa.push([]);
  aoa.push(['Cell-Level Audit Log (Converted & Warnings)']);
  aoa.push(['Cell Ref', 'Row #', 'Column', 'Status', 'Original Value', 'Normalized Value', 'Note']);

  for (const entry of result.diffEntries) {
    if (entry.status === 'converted' || entry.status === 'warning') {
      aoa.push([
        entry.excelRef,
        entry.rowIndex + 2,
        entry.columnHeader,
        entry.status.toUpperCase(),
        entry.originalDisplay,
        entry.normalizedValue === null ? '' : entry.normalizedValue,
        entry.reason ?? '',
      ]);
    }
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = [
    { wch: 16 },
    { wch: 24 },
    { wch: 18 },
    { wch: 14 },
    { wch: 22 },
    { wch: 22 },
    { wch: 36 },
    { wch: 18 },
  ];
  return ws;
}

/** Trigger browser download of the converted formula-safe .xlsx file */
export function downloadFormulaSafeExcel(
  workbookState: WorkbookState,
  result: SheetNormalizationResult,
  settings: NormalizationSettings
): string {
  const wb = buildFormulaSafeWorkbook(workbookState, result, settings);
  const baseName = workbookState.fileName.replace(/\.[^.]+$/, '');
  const outName = `${baseName}_international_sum_ready.xlsx`;
  XLSX.writeFile(wb, outName, { bookType: 'xlsx' });
  return outName;
}
