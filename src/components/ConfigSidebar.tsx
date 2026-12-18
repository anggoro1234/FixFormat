import { RotateCcw } from 'lucide-react';
import type {
  ColumnAnalysis,
  ColumnOverride,
  CsvDelimiter,
  DecimalFormat,
  NormalizationSettings,
  TargetNumberFormat,
} from '../utils/types';

interface ConfigSidebarProps {
  settings: NormalizationSettings;
  columns: ColumnAnalysis[];
  isCsv: boolean;
  csvDelimiter: CsvDelimiter;
  detectedDelimiter?: ',' | ';' | '\t';
  onUpdateSettings: (patch: Partial<NormalizationSettings>) => void;
  onSetColumnOverride: (colIndex: number, override: ColumnOverride) => void;
  onResetColumnOverrides: () => void;
  onChangeCsvDelimiter: (delimiter: CsvDelimiter) => void;
}

const DELIMITER_LABELS: Record<',' | ';' | '\t', string> = {
  ';': 'Semicolon (;)',
  ',': 'Comma (,)',
  '\t': 'Tab (\\t)',
};

export function ConfigSidebar({
  settings,
  columns,
  isCsv,
  csvDelimiter,
  detectedDelimiter,
  onUpdateSettings,
  onSetColumnOverride,
  onResetColumnOverrides,
  onChangeCsvDelimiter,
}: ConfigSidebarProps) {
  const hasManualOverrides = Object.values(settings.columnOverrides).some((v) => v !== 'auto');

  return (
    <aside
      aria-label="Normalization configuration"
      className="w-full space-y-6"
    >
      {/* Format & Export Settings Panel */}
      <section className="rounded-xl border border-slate-800 bg-[#111827] p-5">
        <h2 className="text-sm font-semibold text-slate-100">Target Number Format</h2>
        <p className="mt-1 text-xs text-slate-400">
          Format angka tujuan untuk pratinjau & ekspor Excel
        </p>

        {/* Target Grouping Toggle */}
        <div className="mt-4">
          <span className="block text-xs font-medium text-slate-300">Number Style</span>
          <div
            role="group"
            aria-label="Target number style"
            className="mt-1.5 grid grid-cols-2 gap-1 rounded-lg bg-[#0B1120] p-1 border border-slate-800"
          >
            {(
              [
                { id: 'us_grouped', label: 'US 1,234.56' },
                { id: 'plain_numeric', label: 'Plain 1234.56' },
              ] as Array<{ id: TargetNumberFormat; label: string }>
            ).map((opt) => {
              const active = settings.targetFormat === opt.id;
              return (
                <button
                  key={opt.id}
                  type="button"
                  aria-pressed={active}
                  onClick={() => onUpdateSettings({ targetFormat: opt.id })}
                  className={`rounded-md px-2.5 py-2 font-mono text-xs font-medium transition-colors whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 ${
                    active
                      ? 'bg-slate-800 text-emerald-300'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  {opt.label}
                </button>
              );
            })}
          </div>
        </div>

        {/* Decimal Format Toggle */}
        <div className="mt-4">
          <span className="block text-xs font-medium text-slate-300">Decimal Precision</span>
          <div
            role="group"
            aria-label="Excel decimal format code"
            className="mt-1.5 grid grid-cols-3 gap-1 rounded-lg bg-[#0B1120] p-1 border border-slate-800"
          >
            {(
              [
                {
                  id: 'preserve',
                  label: 'Actual',
                },
                {
                  id: 'two_decimals',
                  label: settings.targetFormat === 'us_grouped' ? '#,##0.00' : '0.00',
                },
                {
                  id: 'whole_number',
                  label: settings.targetFormat === 'us_grouped' ? '#,##0' : '0',
                },
              ] as Array<{ id: DecimalFormat; label: string }>
            ).map((opt) => {
              const active = settings.decimalFormat === opt.id;
              return (
                <button
                  key={opt.id}
                  type="button"
                  aria-pressed={active}
                  onClick={() => onUpdateSettings({ decimalFormat: opt.id })}
                  className={`rounded-md px-2 py-2 font-mono text-xs font-medium transition-colors whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 ${
                    active
                      ? 'bg-slate-800 text-emerald-300'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  {opt.label}
                </button>
              );
            })}
          </div>
          <p className="mt-1.5 text-[11px] text-slate-500">
            Actual mempertahankan desimal asli setiap nominal tanpa pembulatan.
          </p>
        </div>

        {/* CSV Delimiter selector when CSV uploaded */}
        {isCsv && (
          <div className="mt-4 border-t border-slate-800 pt-4">
            <label htmlFor="csv-delimiter-select" className="block text-xs font-medium text-slate-300">
              CSV Delimiter (Pemisah Kolom)
            </label>
            <select
              id="csv-delimiter-select"
              value={csvDelimiter}
              onChange={(e) => onChangeCsvDelimiter(e.target.value as CsvDelimiter)}
              className="mt-1.5 w-full rounded-lg border border-slate-700 bg-[#0B1120] px-3 py-2 text-xs text-slate-100 focus:border-emerald-500 focus:outline-none focus:ring-1 focus:ring-emerald-500"
            >
              <option value="auto">
                Auto ({detectedDelimiter ? DELIMITER_LABELS[detectedDelimiter] : 'Comma'})
              </option>
              <option value=";">Semicolon (;)</option>
              <option value=",">Comma (,)</option>
              <option value={'\t'}>Tab (\t)</option>
            </select>
          </div>
        )}

        {/* Export Workbook Options */}
        <div className="mt-5 space-y-3 border-t border-slate-800 pt-4">
          <span className="block text-xs font-medium text-slate-300">Excel Export Options</span>

          <label className="flex cursor-pointer items-start gap-2.5 text-xs text-slate-300">
            <input
              type="checkbox"
              checked={settings.includeTotalsRow}
              onChange={(e) => onUpdateSettings({ includeTotalsRow: e.target.checked })}
              className="mt-0.5 h-4 w-4 rounded border-slate-600 bg-slate-900 text-emerald-500 focus:ring-emerald-500"
            />
            <span>
              <span className="block font-medium text-slate-200">Append =SUM() totals row</span>
              <span className="block text-slate-400">
                Tambah baris TOTAL rumus Excel di bawah tabel
              </span>
            </span>
          </label>

          <label className="flex cursor-pointer items-start gap-2.5 text-xs text-slate-300">
            <input
              type="checkbox"
              checked={settings.includeConversionLog}
              onChange={(e) => onUpdateSettings({ includeConversionLog: e.target.checked })}
              className="mt-0.5 h-4 w-4 rounded border-slate-600 bg-slate-900 text-emerald-500 focus:ring-emerald-500"
            />
            <span>
              <span className="block font-medium text-slate-200">Include Conversion_Log sheet</span>
              <span className="block text-slate-400">
                Sertakan ringkasan perubahan & peringatan
              </span>
            </span>
          </label>
        </div>
      </section>

      {/* Column-level Type Override Controls */}
      <section
        id="columns-section"
        className="rounded-xl border border-slate-800 bg-[#111827] p-5"
      >
        <div className="flex items-center justify-between gap-2">
          <div>
            <h2 className="text-sm font-semibold text-slate-100">Column Type Overrides</h2>
            <p className="mt-0.5 text-xs text-slate-400">
              Atur tipe tiap kolom ({columns.length} columns)
            </p>
          </div>
          {hasManualOverrides && (
            <button
              type="button"
              onClick={onResetColumnOverrides}
              className="inline-flex items-center gap-1 text-xs font-medium text-emerald-400 transition-colors hover:text-emerald-300 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 whitespace-nowrap"
            >
              <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Reset</span>
            </button>
          )}
        </div>

        <div className="mt-4 divide-y divide-slate-800/80 max-h-[460px] overflow-y-auto pr-1">
          {columns.map((col) => {
            const autoLabel =
              col.detectedType === 'numeric'
                ? 'Auto · Numeric'
                : col.detectedType === 'date'
                  ? 'Auto · Date'
                  : 'Auto · Text';

            return (
              <div key={col.colIndex} className="py-3 first:pt-0 last:pb-0">
                <div className="flex items-baseline justify-between gap-2">
                  <label
                    htmlFor={`col-override-${col.colIndex}`}
                    className="truncate text-xs font-semibold text-slate-200"
                    title={col.header}
                  >
                    <span className="mr-1.5 font-mono text-slate-500">{col.excelCol}</span>
                    {col.header}
                  </label>
                  {col.warningCount > 0 && (
                    <span className="shrink-0 text-[11px] font-medium text-amber-400 tabular-nums">
                      {col.warningCount} warn
                    </span>
                  )}
                </div>

                <p className="mt-0.5 truncate text-[11px] text-slate-500" title={col.detectionReason}>
                  {col.detectionReason}
                </p>

                <select
                  id={`col-override-${col.colIndex}`}
                  aria-label={`Column type for ${col.header}`}
                  value={col.override}
                  onChange={(e) =>
                    onSetColumnOverride(col.colIndex, e.target.value as ColumnOverride)
                  }
                  className={`mt-1.5 w-full rounded-md border px-2.5 py-1.5 text-xs transition-colors focus:border-emerald-500 focus:outline-none focus:ring-1 focus:ring-emerald-500 ${
                    col.override !== 'auto'
                      ? 'border-emerald-500/50 bg-emerald-950/20 text-emerald-200'
                      : 'border-slate-700 bg-[#0B1120] text-slate-200'
                  }`}
                >
                  <option value="auto">{autoLabel}</option>
                  <option value="numeric">Numeric (SUM-ready)</option>
                  <option value="text">Text (Keep as-is)</option>
                  <option value="date">Date (YYYY-MM-DD)</option>
                </select>
              </div>
            );
          })}
        </div>
      </section>
    </aside>
  );
}
