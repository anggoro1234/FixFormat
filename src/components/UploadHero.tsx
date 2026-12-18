import { useRef, useState } from 'react';
import { AlertTriangle, ArrowRight, FileSpreadsheet, Lock, Upload } from 'lucide-react';

interface UploadHeroProps {
  onFileSelected: (file: File) => void;
  onLoadSample: () => void;
  isLoading: boolean;
  errorMessage: string | null;
}

const CONVERSION_EXAMPLES = [
  {
    label: 'Currency & Indonesian grouping',
    labelId: 'Mata uang & pemisah ribuan',
    before: 'Rp 1.250.000,50',
    after: '1,250,000.50',
    note: 'True numeric cell (t: n)',
  },
  {
    label: 'Accounting & trailing negatives',
    labelId: 'Format minus akuntansi',
    before: '(450.000,00) / 125.500-',
    after: '-450,000.00 / -125,500.00',
    note: 'SUM & SUMIFS compatible',
  },
  {
    label: 'Barcodes, SKUs & leading zeros',
    labelId: 'Barcode & kode berawalan nol',
    before: '0899123456789',
    after: '0899123456789',
    note: 'Locked as Text (@)',
  },
  {
    label: 'Semicolon & tab CSV files',
    labelId: 'Pemisah CSV otomatis',
    before: 'Kode;Produk;Harga',
    after: 'Auto-detected (; , Tab)',
    note: 'Exports clean .xlsx',
  },
];

export function UploadHero({
  onFileSelected,
  onLoadSample,
  isLoading,
  errorMessage,
}: UploadHeroProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      onFileSelected(file);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      onFileSelected(file);
      e.target.value = '';
    }
  };

  return (
    <main className="mx-auto max-w-[1280px] px-6 py-10 lg:py-14">
      <section id="upload-section" className="grid grid-cols-1 gap-10 lg:grid-cols-12 lg:items-stretch">
        {/* Left column: clear bilingual value proposition */}
        <div className="flex flex-col justify-between lg:col-span-5">
          <div>
            <p className="text-sm font-medium text-emerald-400">
              Indonesian Locale to International Excel
            </p>
            <h1
              className="mt-3 text-3xl font-bold tracking-tight text-slate-50 sm:text-4xl lg:text-[2.65rem] lg:leading-[1.12]"
              style={{ textWrap: 'balance' }}
            >
              Fix Indonesian Excel numbers so SUM and SUMIFS never fail
            </h1>
            <p className="mt-4 text-base leading-relaxed text-slate-300">
              Convert text-formatted Rupiah strings, dot-thousands, comma-decimals, and semicolon CSV exports into genuine numeric spreadsheet cells—while keeping barcodes, SKUs, and non-target sheets intact.
            </p>
            <p className="mt-3 text-sm leading-relaxed text-slate-400">
              Ubah format angka lokal Indonesia (<span className="font-mono text-slate-300">1.250.000,50</span>,{' '}
              <span className="font-mono text-slate-300">Rp</span>, kurung minus) menjadi angka Excel standar internasional siap rumus.
            </p>
          </div>

          <div
            id="privacy-section"
            className="mt-8 flex items-start gap-3 border-t border-slate-800 pt-5 text-sm text-slate-400"
          >
            <Lock className="mt-0.5 h-4 w-4 shrink-0 text-emerald-400" aria-hidden="true" />
            <div>
              <p className="font-medium text-slate-200">100% browser-local processing</p>
              <p className="mt-0.5 text-xs leading-relaxed text-slate-400">
                Files stay on your device. No server upload, no cloud storage. Semua proses konversi berjalan langsung di browser Anda.
              </p>
            </div>
          </div>
        </div>

        {/* Right column: drag-and-drop upload surface */}
        <div className="lg:col-span-7">
          <div
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            className={`flex h-full min-h-[320px] flex-col items-center justify-center rounded-xl border border-dashed p-8 text-center transition-colors ${
              isDragging
                ? 'border-emerald-400 bg-emerald-950/25'
                : 'border-slate-700 bg-[#111827] hover:border-slate-500'
            }`}
          >
            <input
              ref={inputRef}
              id="spreadsheet-file-input"
              type="file"
              accept=".xlsx,.xls,.csv,.tsv,.html,.htm"
              onChange={handleFileChange}
              className="sr-only"
              aria-label="Upload Excel or CSV spreadsheet file"
            />

            <div className="flex h-12 w-12 items-center justify-center rounded-lg border border-slate-700 bg-slate-900 text-emerald-400">
              <Upload className="h-5 w-5" aria-hidden="true" />
            </div>

            <h2 className="mt-5 text-lg font-semibold text-slate-100">
              {isLoading ? 'Reading spreadsheet...' : 'Drop your Excel or CSV file here'}
            </h2>
            <p className="mt-1.5 max-w-md text-sm text-slate-400">
              Supports <span className="font-mono text-slate-200">.xlsx</span>,{' '}
              <span className="font-mono text-slate-200">.xls</span>, and{' '}
              <span className="font-mono text-slate-200">.csv</span> (auto-detects{' '}
              <span className="font-mono text-slate-300">;</span>,{' '}
              <span className="font-mono text-slate-300">,</span>, and Tab delimiters).
              <br />
              Tarik dan lepas file di sini, atau pilih file dari perangkat Anda.
            </p>

            <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
              <button
                type="button"
                disabled={isLoading}
                onClick={() => inputRef.current?.click()}
                className="inline-flex min-h-[42px] items-center gap-2 rounded-lg bg-emerald-600 px-5 py-2.5 text-sm font-semibold text-white transition-colors hover:bg-emerald-500 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 disabled:opacity-60 whitespace-nowrap shrink-0"
              >
                <Upload className="h-4 w-4 shrink-0" aria-hidden="true" />
                <span>Choose File</span>
              </button>

              <button
                type="button"
                disabled={isLoading}
                onClick={onLoadSample}
                className="inline-flex min-h-[42px] items-center gap-2 rounded-lg border border-slate-700 bg-slate-900 px-5 py-2.5 text-sm font-semibold text-slate-100 transition-colors hover:border-slate-500 hover:bg-slate-800 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-400 disabled:opacity-60 whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="h-4 w-4 shrink-0 text-emerald-400" aria-hidden="true" />
                <span>Load Sample Indonesian Dataset</span>
              </button>
            </div>

            {errorMessage && (
              <div
                role="alert"
                className="mt-5 flex max-w-lg items-center gap-2.5 rounded-lg border border-rose-500/40 bg-rose-950/40 px-4 py-2.5 text-left text-sm text-rose-200"
              >
                <AlertTriangle className="h-4 w-4 shrink-0 text-rose-400" aria-hidden="true" />
                <span>{errorMessage}</span>
              </div>
            )}
          </div>
        </div>
      </section>

      {/* Bottom full-width hairline reference strip */}
      <section id="rules-section" className="mt-12 border-t border-slate-800 pt-8">
        <div className="flex flex-col justify-between gap-2 sm:flex-row sm:items-baseline">
          <h2 className="text-base font-semibold text-slate-100">
            What the Normalization Engine Handles Automatically
          </h2>
          <p className="text-xs text-slate-400">
            Aturan konversi otomatis · Override per kolom tersedia setelah file dimuat
          </p>
        </div>

        <div className="mt-5 grid grid-cols-1 divide-y divide-slate-800 rounded-xl border border-slate-800 bg-[#111827] sm:grid-cols-2 sm:divide-y-0 lg:grid-cols-4 lg:divide-x">
          {CONVERSION_EXAMPLES.map((item) => (
            <div key={item.label} className="p-5">
              <p className="text-sm font-medium text-slate-100">{item.label}</p>
              <p className="mt-0.5 text-xs text-slate-400">{item.labelId}</p>
              <div className="mt-3.5 space-y-1.5 font-mono text-xs tabular-nums">
                <div className="text-slate-400">{item.before}</div>
                <div className="flex items-center gap-1.5 font-medium text-emerald-400">
                  <ArrowRight className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
                  <span>{item.after}</span>
                </div>
              </div>
              <p className="mt-3 text-xs text-slate-500">{item.note}</p>
            </div>
          ))}
        </div>
      </section>
    </main>
  );
}
