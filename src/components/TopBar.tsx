import { Download, FileSpreadsheet } from 'lucide-react';

interface TopBarProps {
  hasWorkbook: boolean;
  onExportExcel: () => void;
  onLoadSample: () => void;
  onResetToUpload: () => void;
}

export function TopBar({
  hasWorkbook,
  onExportExcel,
  onLoadSample,
  onResetToUpload,
}: TopBarProps) {
  return (
    <header className="sticky top-0 z-30 border-b border-slate-800/90 bg-[#0B1120]/95 backdrop-blur-sm">
      <div className="mx-auto flex max-w-[1400px] items-center justify-between gap-8 px-6 py-3.5">
        {/* Zone 1: Single-element brand wordmark */}
        <button
          type="button"
          onClick={onResetToUpload}
          className="text-left text-lg font-bold tracking-tight text-slate-50 transition-colors hover:text-emerald-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400/70 whitespace-nowrap shrink-0"
        >
          AngkaFix
        </button>

        {/* Zone 2: Clean single-line navigation links */}
        <nav aria-label="Workspace sections" className="hidden md:flex items-center gap-7 text-sm font-medium text-slate-400">
          {hasWorkbook ? (
            <>
              <a
                href="#summary-section"
                className="transition-colors hover:text-slate-100 whitespace-nowrap shrink-0"
              >
                Summary
              </a>
              <a
                href="#columns-section"
                className="transition-colors hover:text-slate-100 whitespace-nowrap shrink-0"
              >
                Columns
              </a>
              <a
                href="#sum-check-section"
                className="transition-colors hover:text-slate-100 whitespace-nowrap shrink-0"
              >
                SUM Check
              </a>
              <a
                href="#preview-section"
                className="transition-colors hover:text-slate-100 whitespace-nowrap shrink-0"
              >
                Preview
              </a>
            </>
          ) : (
            <>
              <a
                href="#upload-section"
                className="transition-colors hover:text-slate-100 whitespace-nowrap shrink-0"
              >
                Upload File
              </a>
              <a
                href="#rules-section"
                className="transition-colors hover:text-slate-100 whitespace-nowrap shrink-0"
              >
                Conversion Rules
              </a>
              <a
                href="#privacy-section"
                className="transition-colors hover:text-slate-100 whitespace-nowrap shrink-0"
              >
                Local Processing
              </a>
            </>
          )}
        </nav>

        {/* Zone 3: Single primary action button */}
        <div className="flex items-center shrink-0">
          {hasWorkbook ? (
            <button
              type="button"
              onClick={onExportExcel}
              className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-4 py-2 text-sm font-semibold text-white transition-colors hover:bg-emerald-500 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 whitespace-nowrap shrink-0"
            >
              <Download className="h-4 w-4 shrink-0" aria-hidden="true" />
              <span>Export .xlsx</span>
            </button>
          ) : (
            <button
              type="button"
              onClick={onLoadSample}
              className="inline-flex items-center gap-2 rounded-lg bg-emerald-600 px-4 py-2 text-sm font-semibold text-white transition-colors hover:bg-emerald-500 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 whitespace-nowrap shrink-0"
            >
              <FileSpreadsheet className="h-4 w-4 shrink-0" aria-hidden="true" />
              <span>Load Sample</span>
            </button>
          )}
        </div>
      </div>
    </header>
  );
}
