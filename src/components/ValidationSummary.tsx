import { AlertTriangle, Check, Copy, Download, FileSpreadsheet, Upload } from 'lucide-react';
import { formatNormalizedNumber } from '../utils/normalizer';
import type {
  NormalizationSettings,
  SheetNormalizationResult,
  WorkbookState,
} from '../utils/types';

interface ValidationSummaryProps {
  workbook: WorkbookState;
  activeSheet: string;
  result: SheetNormalizationResult;
  settings: NormalizationSettings;
  copiedTsv: boolean;
  lastExportedFile: string | null;
  onSelectSheet: (sheetName: string) => void;
  onCopyTsv: () => void;
  onExportExcel: () => void;
  onChangeFile: () => void;
  onJumpToWarnings: () => void;
}

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function ValidationSummary({
  workbook,
  activeSheet,
  result,
  settings,
  copiedTsv,
  lastExportedFile,
  onSelectSheet,
  onCopyTsv,
  onExportExcel,
  onChangeFile,
  onJumpToWarnings,
}: ValidationSummaryProps) {
  const numericColumns = result.columns.filter((c) => c.effectiveType === 'numeric');
  const otherSheetCount = workbook.sheetNames.length - 1;

  return (
    <div id="summary-section" className="space-y-6">
      {/* File Context & Quick Actions Bar */}
      <section className="rounded-xl border border-slate-800 bg-[#111827] px-5 py-4">
        <div className="flex flex-col gap-4 xl:flex-row xl:items-center xl:justify-between">
          <div className="min-w-0">
            <div className="flex items-center gap-2.5">
              <FileSpreadsheet className="h-4 w-4 shrink-0 text-emerald-400" aria-hidden="true" />
              <h1 className="truncate text-base font-semibold text-slate-50" title={workbook.fileName}>
                {workbook.fileName}
              </h1>
            </div>
            <div className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-1 text-xs text-slate-400 tabular-nums">
              <span>{formatFileSize(workbook.fileSize)}</span>
              <span aria-hidden="true">·</span>
              <span>{result.totalRows.toLocaleString('en-US')} rows</span>
              <span aria-hidden="true">·</span>
              <span>{result.totalCols} columns</span>
              {workbook.fileType === 'csv' && workbook.detectedDelimiter && (
                <>
                  <span aria-hidden="true">·</span>
                  <span>
                    Delimiter:{' '}
                    <span className="font-mono text-slate-300">
                      {workbook.detectedDelimiter === '\t'
                        ? 'Tab'
                        : workbook.detectedDelimiter === ';'
                          ? 'Semicolon (;)'
                          : 'Comma (,)'}
                    </span>
                  </span>
                </>
              )}
              {otherSheetCount > 0 && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-slate-300">
                    {otherSheetCount} other {otherSheetCount === 1 ? 'sheet' : 'sheets'} preserved untouched
                  </span>
                </>
              )}
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2.5 shrink-0">
            {workbook.sheetNames.length > 1 && (
              <div className="flex items-center gap-2">
                <label htmlFor="sheet-selector" className="text-xs font-medium text-slate-400 whitespace-nowrap">
                  Sheet:
                </label>
                <select
                  id="sheet-selector"
                  aria-label="Select worksheet"
                  value={activeSheet}
                  onChange={(e) => onSelectSheet(e.target.value)}
                  className="rounded-lg border border-slate-700 bg-[#0B1120] px-3 py-2 text-xs font-medium text-slate-100 focus:border-emerald-500 focus:outline-none focus:ring-1 focus:ring-emerald-500"
                >
                  {workbook.sheetNames.map((name) => (
                    <option key={name} value={name}>
                      {name}
                    </option>
                  ))}
                </select>
              </div>
            )}

            <button
              type="button"
              onClick={onCopyTsv}
              className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-700 bg-slate-900 px-3.5 py-2 text-xs font-semibold text-slate-100 transition-colors hover:border-slate-500 hover:bg-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 whitespace-nowrap shrink-0"
            >
              {copiedTsv ? (
                <>
                  <Check className="h-3.5 w-3.5 text-emerald-400" aria-hidden="true" />
                  <span className="text-emerald-300">Copied TSV</span>
                </>
              ) : (
                <>
                  <Copy className="h-3.5 w-3.5 text-slate-400" aria-hidden="true" />
                  <span>Copy TSV</span>
                </>
              )}
            </button>

            <button
              type="button"
              onClick={onExportExcel}
              className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg bg-emerald-600 px-4 py-2 text-xs font-semibold text-white transition-colors hover:bg-emerald-500 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Export .xlsx</span>
            </button>

            <button
              type="button"
              onClick={onChangeFile}
              className="inline-flex min-h-[38px] items-center gap-1.5 rounded-lg border border-slate-800 bg-transparent px-3 py-2 text-xs font-medium text-slate-400 transition-colors hover:border-slate-700 hover:text-slate-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 whitespace-nowrap shrink-0"
            >
              <Upload className="h-3.5 w-3.5" aria-hidden="true" />
              <span>New File</span>
            </button>
          </div>
        </div>

        {lastExportedFile && (
          <p className="mt-3 border-t border-slate-800/80 pt-2.5 text-xs text-emerald-300">
            Exported <span className="font-mono break-all">{lastExportedFile}</span> with true numeric cells (
            <code className="font-mono text-emerald-200">t: n</code>).
          </p>
        )}
      </section>

      {/* 4-Metric Validation KPI Strip (single elevation, hairline divided) */}
      <section
        aria-label="Conversion metrics"
        className="grid grid-cols-2 divide-y divide-slate-800 rounded-xl border border-slate-800 bg-[#111827] sm:grid-cols-4 sm:divide-x sm:divide-y-0"
      >
        <div className="p-5">
          <p className="text-xs font-medium text-slate-400">Total Rows</p>
          <p className="mt-1.5 font-mono text-2xl font-semibold text-slate-50 tabular-nums">
            {result.totalRows.toLocaleString('en-US')}
          </p>
          <p className="mt-1 text-[11px] text-slate-500">Baris data aktif</p>
        </div>

        <div className="p-5">
          <p className="text-xs font-medium text-slate-400">Converted Cells</p>
          <p className="mt-1.5 font-mono text-2xl font-semibold text-emerald-400 tabular-nums">
            {result.convertedCells.toLocaleString('en-US')}
          </p>
          <p className="mt-1 text-[11px] text-slate-500">Sel diubah ke format standar</p>
        </div>

        <div className="p-5">
          <div className="flex items-center justify-between gap-2">
            <p className="text-xs font-medium text-slate-400">Warnings</p>
            {result.warningCells > 0 && (
              <button
                type="button"
                onClick={onJumpToWarnings}
                className="text-[11px] font-medium text-amber-400 underline-offset-2 hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-amber-400"
              >
                Inspect
              </button>
            )}
          </div>
          <p
            className={`mt-1.5 font-mono text-2xl font-semibold tabular-nums ${
              result.warningCells > 0 ? 'text-amber-400' : 'text-slate-200'
            }`}
          >
            {result.warningCells.toLocaleString('en-US')}
          </p>
          <p className="mt-1 text-[11px] text-slate-500">
            {result.warningCells > 0
              ? `${result.warningRowIndices.size} ${result.warningRowIndices.size === 1 ? 'row needs' : 'rows need'} review`
              : 'No parse failures'}
          </p>
        </div>

        <div className="p-5">
          <p className="text-xs font-medium text-slate-400">SUM-Ready Columns</p>
          <p className="mt-1.5 font-mono text-2xl font-semibold text-slate-50 tabular-nums">
            {numericColumns.length}
            <span className="text-sm font-normal text-slate-500"> / {result.totalCols}</span>
          </p>
          <p className="mt-1 text-[11px] text-slate-500">Kolom angka siap rumus</p>
        </div>
      </section>

      {/* Live SUM Verification Table */}
      <section
        id="sum-check-section"
        className="rounded-xl border border-slate-800 bg-[#111827] overflow-hidden"
      >
        <div className="flex flex-col justify-between gap-1 border-b border-slate-800 px-5 py-3.5 sm:flex-row sm:items-center">
          <div>
            <h2 className="text-sm font-semibold text-slate-100">
              Live SUM Verification per Numeric Column
            </h2>
            <p className="text-xs text-slate-400">
              Perbandingan hasil =SUM() sebelum vs sesudah konversi teks angka Indonesia
            </p>
          </div>
          {numericColumns.length > 0 && (
            <span className="font-mono text-xs text-slate-400 tabular-nums">
              {numericColumns.length} numeric {numericColumns.length === 1 ? 'column' : 'columns'}
            </span>
          )}
        </div>

        {numericColumns.length === 0 ? (
          <div className="px-5 py-8 text-center text-sm text-slate-400">
            No numeric columns selected in this sheet. Switch a column override to{' '}
            <span className="font-medium text-slate-200">Numeric (SUM-ready)</span> in the sidebar to verify totals.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-800 bg-[#0E1628] text-slate-400">
                  <th scope="col" className="px-5 py-2.5 font-medium">
                    Column
                  </th>
                  <th scope="col" className="px-4 py-2.5 text-right font-medium whitespace-nowrap">
                    Raw Excel SUM
                  </th>
                  <th scope="col" className="px-4 py-2.5 text-right font-medium whitespace-nowrap">
                    Normalized SUM
                  </th>
                  <th scope="col" className="px-4 py-2.5 text-right font-medium whitespace-nowrap">
                    Recovered Delta
                  </th>
                  <th scope="col" className="px-5 py-2.5 text-right font-medium whitespace-nowrap">
                    Audit Status
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-800/70">
                {numericColumns.map((col) => {
                  const fmtRaw = formatNormalizedNumber(
                    col.rawExcelSum,
                    settings.targetFormat,
                    settings.decimalFormat,
                    col.isPercentColumn,
                    col.maxDecimalPlaces
                  );
                  const fmtNorm = formatNormalizedNumber(
                    col.normalizedSum,
                    settings.targetFormat,
                    settings.decimalFormat,
                    col.isPercentColumn,
                    col.maxDecimalPlaces
                  );
                  const fmtDelta = formatNormalizedNumber(
                    Math.abs(col.recoveredDelta),
                    settings.targetFormat,
                    settings.decimalFormat,
                    col.isPercentColumn,
                    col.maxDecimalPlaces
                  );
                  const deltaPrefix =
                    col.recoveredDelta > 0 ? '+' : col.recoveredDelta < 0 ? '-' : '';

                  return (
                    <tr key={col.colIndex} className="transition-colors hover:bg-slate-800/35">
                      <td className="px-5 py-3 font-medium text-slate-100 whitespace-nowrap">
                        <span className="mr-2 font-mono text-slate-500">{col.excelCol}</span>
                        {col.header}
                      </td>
                      <td className="px-4 py-3 text-right font-mono text-slate-400 tabular-nums whitespace-nowrap">
                        {fmtRaw}
                      </td>
                      <td className="px-4 py-3 text-right font-mono font-semibold text-emerald-400 tabular-nums whitespace-nowrap">
                        {fmtNorm}
                      </td>
                      <td className="px-4 py-3 text-right font-mono tabular-nums whitespace-nowrap">
                        {col.recoveredDelta === 0 ? (
                          <span className="text-slate-500">0</span>
                        ) : (
                          <span
                            className={
                              col.recoveredDelta > 0 ? 'text-emerald-300' : 'text-amber-300'
                            }
                          >
                            {deltaPrefix}
                            {fmtDelta}
                          </span>
                        )}
                      </td>
                      <td className="px-5 py-3 text-right whitespace-nowrap">
                        <span className="text-slate-400 tabular-nums">
                          {col.convertedCount} converted
                        </span>
                        {col.warningCount > 0 && (
                          <span className="ml-2 inline-flex items-center gap-1 font-medium text-amber-400 tabular-nums">
                            <AlertTriangle className="h-3 w-3" aria-hidden="true" />
                            {col.warningCount} warning
                          </span>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
