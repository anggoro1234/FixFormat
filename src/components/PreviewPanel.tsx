import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Columns3,
  Minus,
  Search,
  Table2,
} from 'lucide-react';
import type {
  CellConversionStatus,
  NormalizedCell,
  SheetNormalizationResult,
} from '../utils/types';

export type PreviewStatusFilter = 'all' | 'converted' | 'warning' | 'unchanged';
type PreviewMode = 'side_by_side' | 'spreadsheet_grid';

interface PreviewPanelProps {
  result: SheetNormalizationResult;
  statusFilter: PreviewStatusFilter;
  onChangeStatusFilter: (filter: PreviewStatusFilter) => void;
}

const MAX_INITIAL_ITEMS = 150;

function StatusLabel({ status }: { status: CellConversionStatus }) {
  if (status === 'converted') {
    return (
      <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-400 whitespace-nowrap">
        <CheckCircle2 className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
        <span>Converted</span>
      </span>
    );
  }
  if (status === 'warning') {
    return (
      <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-400 whitespace-nowrap">
        <AlertTriangle className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
        <span>Warning</span>
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1.5 text-xs text-slate-400 whitespace-nowrap">
      <Minus className="h-3.5 w-3.5 shrink-0 text-slate-500" aria-hidden="true" />
      <span>Unchanged</span>
    </span>
  );
}

export function PreviewPanel({
  result,
  statusFilter,
  onChangeStatusFilter,
}: PreviewPanelProps) {
  const [viewMode, setViewMode] = useState<PreviewMode>('side_by_side');
  const [selectedCol, setSelectedCol] = useState<string>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [showAllRows, setShowAllRows] = useState(false);

  const normalizedQuery = searchQuery.trim().toLowerCase();

  // Filtered entries for Side-by-Side Cell Diff Table
  const filteredDiffEntries = useMemo(() => {
    return result.diffEntries.filter((entry) => {
      if (statusFilter !== 'all' && entry.status !== statusFilter) return false;
      if (selectedCol !== 'all' && String(entry.colIndex) !== selectedCol) return false;
      if (normalizedQuery) {
        const haystack =
          `${entry.excelRef} ${entry.columnHeader} ${entry.originalDisplay} ${entry.formattedPreview} ${entry.reason ?? ''}`.toLowerCase();
        if (!haystack.includes(normalizedQuery)) return false;
      }
      return true;
    });
  }, [result.diffEntries, statusFilter, selectedCol, normalizedQuery]);

  // Filtered rows for Full Spreadsheet Grid View
  const filteredGridRows = useMemo(() => {
    return result.rows
      .map((cells, rowIndex) => ({ rowIndex, cells }))
      .filter(({ rowIndex, cells }) => {
        if (statusFilter === 'warning') {
          if (!result.warningRowIndices.has(rowIndex)) return false;
        } else if (statusFilter === 'converted') {
          if (!cells.some((c) => c.status === 'converted')) return false;
        } else if (statusFilter === 'unchanged') {
          if (cells.some((c) => c.status === 'converted' || c.status === 'warning')) return false;
        }

        if (normalizedQuery) {
          const matchesAny = cells.some((c) =>
            `${c.originalDisplay} ${c.formattedPreview} ${c.reason ?? ''}`
              .toLowerCase()
              .includes(normalizedQuery)
          );
          if (!matchesAny && !String(rowIndex + 2).includes(normalizedQuery)) return false;
        }
        return true;
      });
  }, [result.rows, result.warningRowIndices, statusFilter, normalizedQuery]);

  const displayedDiffEntries = showAllRows
    ? filteredDiffEntries
    : filteredDiffEntries.slice(0, MAX_INITIAL_ITEMS);

  const displayedGridRows = showAllRows
    ? filteredGridRows
    : filteredGridRows.slice(0, MAX_INITIAL_ITEMS);

  const totalVisibleCount =
    viewMode === 'side_by_side' ? filteredDiffEntries.length : filteredGridRows.length;
  const shownCount =
    viewMode === 'side_by_side' ? displayedDiffEntries.length : displayedGridRows.length;

  const gridStatusCounts = useMemo(() => {
    let converted = 0;
    let unchanged = 0;
    for (let i = 0; i < result.rows.length; i++) {
      const cells = result.rows[i];
      if (cells.some((c) => c.status === 'converted')) converted++;
      if (!cells.some((c) => c.status === 'converted' || c.status === 'warning')) unchanged++;
    }
    return {
      all: result.totalRows,
      converted,
      warning: result.warningRowIndices.size,
      unchanged,
    };
  }, [result.rows, result.totalRows, result.warningRowIndices]);

  const filterCounts =
    viewMode === 'side_by_side'
      ? {
          all: result.diffEntries.length,
          converted: result.convertedCells,
          warning: result.warningCells,
          unchanged: result.unchangedCells,
        }
      : gridStatusCounts;

  return (
    <section
      id="preview-section"
      className="rounded-xl border border-slate-800 bg-[#111827] overflow-hidden"
    >
      {/* Header & Controls Toolbar */}
      <div className="border-b border-slate-800 px-5 py-4 space-y-3.5">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h2 className="text-sm font-semibold text-slate-100">
              Live Conversion Preview & Audit
            </h2>
            <p className="text-xs text-slate-400">
              Periksa nilai asli vs hasil normalisasi sebelum ekspor Excel
            </p>
          </div>

          {/* View Mode Segmented Switch */}
          <div
            role="group"
            aria-label="Preview display mode"
            className="inline-flex rounded-lg border border-slate-800 bg-[#0B1120] p-1 self-start sm:self-auto"
          >
            <button
              type="button"
              aria-pressed={viewMode === 'side_by_side'}
              onClick={() => {
                setViewMode('side_by_side');
                setShowAllRows(false);
              }}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 ${
                viewMode === 'side_by_side'
                  ? 'bg-slate-800 text-slate-100'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
            >
              <Columns3 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Side-by-Side Diff</span>
            </button>
            <button
              type="button"
              aria-pressed={viewMode === 'spreadsheet_grid'}
              onClick={() => {
                setViewMode('spreadsheet_grid');
                setShowAllRows(false);
              }}
              className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 ${
                viewMode === 'spreadsheet_grid'
                  ? 'bg-slate-800 text-slate-100'
                  : 'text-slate-400 hover:text-slate-200'
              }`}
            >
              <Table2 className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Spreadsheet Grid</span>
            </button>
          </div>
        </div>

        {/* Filter Row: Status filter buttons + Column selector + Search */}
        <div className="flex flex-col gap-2.5 lg:flex-row lg:items-center lg:justify-between">
          <div
            role="group"
            aria-label="Filter by conversion status"
            className="flex flex-wrap items-center gap-1 rounded-lg border border-slate-800 bg-[#0B1120] p-1"
          >
            {(
              [
                { id: 'all', label: 'All', count: filterCounts.all },
                { id: 'converted', label: 'Converted', count: filterCounts.converted },
                { id: 'warning', label: 'Warnings', count: filterCounts.warning },
                { id: 'unchanged', label: 'Unchanged', count: filterCounts.unchanged },
              ] as Array<{ id: PreviewStatusFilter; label: string; count: number }>
            ).map((tab) => {
              const active = statusFilter === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  aria-pressed={active}
                  onClick={() => {
                    onChangeStatusFilter(tab.id);
                    setShowAllRows(false);
                  }}
                  className={`inline-flex items-center gap-1.5 rounded-md px-2.5 py-1.5 text-xs font-medium transition-colors whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 ${
                    active
                      ? 'bg-slate-800 text-slate-50'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  <span>{tab.label}</span>
                  <span
                    className={`font-mono text-[11px] tabular-nums ${
                      tab.id === 'warning' && tab.count > 0
                        ? 'text-amber-400'
                        : active
                          ? 'text-emerald-300'
                          : 'text-slate-500'
                    }`}
                  >
                    {tab.count}
                  </span>
                </button>
              );
            })}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {viewMode === 'side_by_side' && (
              <select
                aria-label="Filter by column"
                value={selectedCol}
                onChange={(e) => {
                  setSelectedCol(e.target.value);
                  setShowAllRows(false);
                }}
                className="rounded-lg border border-slate-700 bg-[#0B1120] px-2.5 py-1.5 text-xs text-slate-200 focus:border-emerald-500 focus:outline-none focus:ring-1 focus:ring-emerald-500"
              >
                <option value="all">All Columns</option>
                {result.columns.map((c) => (
                  <option key={c.colIndex} value={String(c.colIndex)}>
                    {c.excelCol} · {c.header}
                  </option>
                ))}
              </select>
            )}

            <div className="relative flex-1 sm:w-56 sm:flex-none">
              <Search
                className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-500"
                aria-hidden="true"
              />
              <input
                type="search"
                aria-label="Search preview values"
                value={searchQuery}
                onChange={(e) => {
                  setSearchQuery(e.target.value);
                  setShowAllRows(false);
                }}
                placeholder="Search values or cell..."
                className="w-full rounded-lg border border-slate-700 bg-[#0B1120] py-1.5 pl-8 pr-3 text-xs text-slate-100 placeholder:text-slate-500 focus:border-emerald-500 focus:outline-none focus:ring-1 focus:ring-emerald-500"
              />
            </div>
          </div>
        </div>
      </div>

      {/* Warning Banner when warnings exist and user isn't already viewing them */}
      {result.warningCells > 0 && statusFilter !== 'warning' && (
        <div className="flex flex-wrap items-center justify-between gap-2 border-b border-amber-500/25 bg-amber-950/25 px-5 py-2.5 text-xs text-amber-200">
          <div className="flex items-center gap-2">
            <AlertTriangle className="h-4 w-4 shrink-0 text-amber-400" aria-hidden="true" />
            <span>
              {result.warningCells} {result.warningCells === 1 ? 'cell' : 'cells'} failed numeric parsing (highlighted below) and will be preserved as text on export.
            </span>
          </div>
          <button
            type="button"
            onClick={() => onChangeStatusFilter('warning')}
            className="font-semibold text-amber-300 underline-offset-2 hover:underline whitespace-nowrap"
          >
            Show warnings only
          </button>
        </div>
      )}

      {/* Table Body */}
      {viewMode === 'side_by_side' ? (
        <SideBySideDiffTable entries={displayedDiffEntries} />
      ) : (
        <SpreadsheetGridTable
          result={result}
          rows={displayedGridRows}
        />
      )}

      {/* Pagination / Footer Info */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-800 bg-[#0E1628] px-5 py-3 text-xs text-slate-400">
        <span className="tabular-nums">
          Showing {shownCount.toLocaleString('en-US')} of{' '}
          {totalVisibleCount.toLocaleString('en-US')}{' '}
          {viewMode === 'side_by_side' ? 'cells' : 'rows'}
        </span>

        {shownCount < totalVisibleCount && (
          <button
            type="button"
            onClick={() => setShowAllRows(true)}
            className="font-medium text-emerald-400 hover:text-emerald-300 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400"
          >
            Show all {totalVisibleCount.toLocaleString('en-US')}{' '}
            {viewMode === 'side_by_side' ? 'cells' : 'rows'}
          </button>
        )}
      </div>
    </section>
  );
}

function SideBySideDiffTable({ entries }: { entries: NormalizedCell[] }) {
  if (entries.length === 0) {
    return (
      <div className="px-5 py-12 text-center text-sm text-slate-400">
        No cells match the current filter.
      </div>
    );
  }

  return (
    <div className="overflow-x-auto max-h-[540px] overflow-y-auto">
      <table className="w-full border-collapse text-left text-xs">
        <thead className="sticky top-0 z-10 bg-[#0E1628] text-slate-400 shadow-[0_1px_0_0_#1e293b]">
          <tr>
            <th scope="col" className="px-4 py-2.5 font-medium whitespace-nowrap">
              Cell
            </th>
            <th scope="col" className="px-4 py-2.5 font-medium whitespace-nowrap">
              Column
            </th>
            <th scope="col" className="px-4 py-2.5 font-medium whitespace-nowrap">
              Original Value
            </th>
            <th scope="col" className="w-6 px-1 py-2.5" aria-hidden="true" />
            <th scope="col" className="px-4 py-2.5 font-medium whitespace-nowrap">
              Normalized Value
            </th>
            <th scope="col" className="px-4 py-2.5 font-medium whitespace-nowrap">
              Status
            </th>
            <th scope="col" className="px-4 py-2.5 font-medium whitespace-nowrap">
              Detail
            </th>
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-800/70">
          {entries.map((entry) => {
            const isWarning = entry.status === 'warning';
            const isConverted = entry.status === 'converted';
            const isNum = typeof entry.normalizedValue === 'number';

            return (
              <tr
                key={`${entry.rowIndex}-${entry.colIndex}`}
                className={
                  isWarning
                    ? 'bg-amber-500/[0.08] hover:bg-amber-500/[0.13]'
                    : 'transition-colors hover:bg-slate-800/35'
                }
              >
                <td className="px-4 py-2.5 font-mono text-slate-400 tabular-nums whitespace-nowrap">
                  {entry.excelRef}
                </td>
                <td className="px-4 py-2.5 font-medium text-slate-200 whitespace-nowrap">
                  {entry.columnHeader}
                </td>
                <td className="px-4 py-2.5 font-mono text-slate-400 tabular-nums whitespace-nowrap">
                  {entry.originalDisplay}
                </td>
                <td className="px-1 py-2.5 text-center text-slate-600" aria-hidden="true">
                  <ArrowRight className="inline h-3 w-3" />
                </td>
                <td
                  className={`px-4 py-2.5 font-mono tabular-nums whitespace-nowrap ${
                    isWarning
                      ? 'text-amber-300'
                      : isConverted
                        ? 'font-semibold text-emerald-300'
                        : 'text-slate-200'
                  }`}
                >
                  {entry.formattedPreview}
                  {isNum && (
                    <span className="ml-2 text-[10px] font-normal text-slate-500">
                      (n: {entry.normalizedValue})
                    </span>
                  )}
                </td>
                <td className="px-4 py-2.5 whitespace-nowrap">
                  <StatusLabel status={entry.status} />
                </td>
                <td className="px-4 py-2.5 text-slate-400 max-w-[260px] truncate" title={entry.reason}>
                  {entry.reason ?? '—'}
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

function SpreadsheetGridTable({
  result,
  rows,
}: {
  result: SheetNormalizationResult;
  rows: Array<{ rowIndex: number; cells: NormalizedCell[] }>;
}) {
  if (rows.length === 0) {
    return (
      <div className="px-5 py-12 text-center text-sm text-slate-400">
        No rows match the current filter.
      </div>
    );
  }

  return (
    <div className="overflow-x-auto max-h-[540px] overflow-y-auto">
      <table className="w-full border-collapse text-left text-xs">
        <thead className="sticky top-0 z-10 bg-[#0E1628] text-slate-400 shadow-[0_1px_0_0_#1e293b]">
          <tr>
            <th scope="col" className="px-3 py-2.5 font-mono font-medium text-slate-500 whitespace-nowrap">
              Row
            </th>
            {result.columns.map((col) => (
              <th
                key={col.colIndex}
                scope="col"
                className={`px-3.5 py-2.5 font-medium whitespace-nowrap ${
                  col.effectiveType === 'numeric' ? 'text-right' : 'text-left'
                }`}
              >
                <span className="mr-1.5 font-mono text-slate-500">{col.excelCol}</span>
                <span className="text-slate-200">{col.header}</span>
              </th>
            ))}
          </tr>
        </thead>
        <tbody className="divide-y divide-slate-800/70">
          {rows.map(({ rowIndex, cells }) => {
            const rowHasWarning = result.warningRowIndices.has(rowIndex);
            return (
              <tr
                key={rowIndex}
                className={
                  rowHasWarning
                    ? 'bg-amber-500/[0.08] hover:bg-amber-500/[0.13]'
                    : 'transition-colors hover:bg-slate-800/35'
                }
              >
                <td className="px-3 py-2.5 font-mono text-slate-500 tabular-nums whitespace-nowrap">
                  {rowIndex + 2}
                </td>
                {cells.map((cell) => {
                  const col = result.columns[cell.colIndex];
                  const isNumericCol = col.effectiveType === 'numeric';
                  const isWarning = cell.status === 'warning';
                  const isConverted = cell.status === 'converted';

                  return (
                    <td
                      key={cell.colIndex}
                      title={cell.reason}
                      className={`px-3.5 py-2.5 whitespace-nowrap ${
                        isNumericCol ? 'text-right font-mono tabular-nums' : ''
                      }`}
                    >
                      <div
                        className={
                          isWarning
                            ? 'font-medium text-amber-300'
                            : isConverted
                              ? 'font-medium text-emerald-300'
                              : 'text-slate-200'
                        }
                      >
                        {cell.formattedPreview || <span className="text-slate-600">—</span>}
                      </div>
                      {(isConverted || isWarning) &&
                        cell.originalDisplay !== cell.formattedPreview && (
                          <div className="mt-0.5 font-mono text-[10px] text-slate-500">
                            {isWarning ? 'Failed: ' : 'Was: '}
                            {cell.originalDisplay}
                          </div>
                        )}
                    </td>
                  );
                })}
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}
