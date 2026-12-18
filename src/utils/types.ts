export type ColumnOverride = 'auto' | 'numeric' | 'text' | 'date';
export type EffectiveColumnType = 'numeric' | 'text' | 'date';

export type TargetNumberFormat = 'us_grouped' | 'plain_numeric';
export type DecimalFormat = 'preserve' | 'two_decimals' | 'whole_number';
export type CsvDelimiter = 'auto' | ',' | ';' | '\t';

export type CellConversionStatus = 'converted' | 'unchanged' | 'warning' | 'empty';

export interface RawCell {
  /** Original cell value as read from SheetJS or CSV parser */
  rawValue: string | number | boolean | Date | null;
  /** Displayed/formatted string representation from original sheet (e.g. cell.w or String(v)) */
  displayText: string;
  /** Original SheetJS cell type ('s', 'n', 'b', 'd', 'e', 'z') */
  rawType: 'string' | 'number' | 'boolean' | 'date' | 'empty';
  /** Original Excel number format string (`cell.z`) if present in source workbook */
  originalNumFmt?: string;
  /** Original Excel formula string (`cell.f`) if present in source workbook */
  formula?: string;
}

export interface ParsedSheet {
  name: string;
  headers: string[];
  rows: RawCell[][];
}

export interface WorkbookState {
  fileName: string;
  fileSize: number;
  fileType: 'xlsx' | 'xls' | 'csv';
  isSample: boolean;
  /** Raw CSV text retained so user can re-parse if they change delimiter */
  rawCsvText?: string;
  detectedDelimiter?: ',' | ';' | '\t';
  /** Original SheetJS workbook object (kept in memory to preserve non-target sheets untouched on export) */
  originalWorkbook?: unknown;
  sheetNames: string[];
  sheets: Record<string, ParsedSheet>;
}

export interface NormalizedCell {
  rowIndex: number; // 0-based data row index (Excel row is rowIndex + 2)
  colIndex: number;
  columnHeader: string;
  excelRef: string;
  originalDisplay: string;
  originalType: RawCell['rawType'];
  /** Original raw cell value (retained for preserving native Excel date serials untouched) */
  originalRawValue?: RawCell['rawValue'];
  /** Original Excel number format string if present */
  originalNumFmt?: string;
  /** Original Excel formula string if present */
  formula?: string;
  normalizedValue: number | string | null;
  formattedPreview: string;
  status: CellConversionStatus;
  reason?: string;
  isPercent?: boolean;
  /** Exact decimal digit count from the original value (used by 'preserve' decimal mode) */
  decimalPlaces?: number;
}

export interface ColumnAnalysis {
  colIndex: number;
  header: string;
  excelCol: string;
  detectedType: EffectiveColumnType;
  override: ColumnOverride;
  effectiveType: EffectiveColumnType;
  detectionReason: string;
  nonEmptyCount: number;
  convertedCount: number;
  unchangedCount: number;
  warningCount: number;
  /** Sum of cells that were ALREADY true Excel numbers before conversion */
  rawExcelSum: number;
  /** Sum of all valid numeric cells AFTER conversion */
  normalizedSum: number;
  /** Amount rescued from being ignored by Excel SUM */
  recoveredDelta: number;
  alreadyNumericCount: number;
  isPercentColumn: boolean;
  /** Highest decimal precision observed in this column (for exact SUM display) */
  maxDecimalPlaces: number;
}

export interface SheetNormalizationResult {
  sheetName: string;
  totalRows: number;
  totalCols: number;
  totalCells: number;
  convertedCells: number;
  unchangedCells: number;
  warningCells: number;
  emptyCells: number;
  warningRowIndices: Set<number>;
  columns: ColumnAnalysis[];
  rows: NormalizedCell[][];
  /** Flat list of non-empty cells for Side-by-Side Diff auditing */
  diffEntries: NormalizedCell[];
}

export interface NormalizationSettings {
  targetFormat: TargetNumberFormat;
  decimalFormat: DecimalFormat;
  includeTotalsRow: boolean;
  includeConversionLog: boolean;
  columnOverrides: Record<number, ColumnOverride>;
}
