import { useMemo, useRef, useState } from 'react';
import { ConfigSidebar } from './components/ConfigSidebar';
import { PreviewPanel, type PreviewStatusFilter } from './components/PreviewPanel';
import { TopBar } from './components/TopBar';
import { UploadHero } from './components/UploadHero';
import { ValidationSummary } from './components/ValidationSummary';
import { generateTsv, normalizeSheet, parseCsvToSheet } from './utils/normalizer';
import type {
  ColumnOverride,
  CsvDelimiter,
  NormalizationSettings,
  WorkbookState,
} from './utils/types';
import {
  createSampleIndonesianWorkbook,
  downloadFormulaSafeExcel,
  readSpreadsheetFile,
} from './utils/workbook';

const DEFAULT_SETTINGS: NormalizationSettings = {
  targetFormat: 'us_grouped',
  decimalFormat: 'two_decimals',
  includeTotalsRow: true,
  includeConversionLog: true,
  columnOverrides: {},
};

export default function App() {
  const [workbook, setWorkbook] = useState<WorkbookState | null>(null);
  const [activeSheet, setActiveSheet] = useState<string>('');
  const [csvDelimiter, setCsvDelimiter] = useState<CsvDelimiter>('auto');
  const [sheetOverridesMap, setSheetOverridesMap] = useState<
    Record<string, Record<number, ColumnOverride>>
  >({});
  const [settings, setSettings] = useState<Omit<NormalizationSettings, 'columnOverrides'>>({
    targetFormat: DEFAULT_SETTINGS.targetFormat,
    decimalFormat: DEFAULT_SETTINGS.decimalFormat,
    includeTotalsRow: DEFAULT_SETTINGS.includeTotalsRow,
    includeConversionLog: DEFAULT_SETTINGS.includeConversionLog,
  });

  const [isLoading, setIsLoading] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [copiedTsv, setCopiedTsv] = useState(false);
  const [lastExportedFile, setLastExportedFile] = useState<string | null>(null);
  const [statusFilter, setStatusFilter] = useState<PreviewStatusFilter>('all');

  const hiddenFileInputRef = useRef<HTMLInputElement | null>(null);

  const activeOverrides = useMemo(
    () => sheetOverridesMap[activeSheet] ?? {},
    [sheetOverridesMap, activeSheet]
  );

  const fullSettings: NormalizationSettings = useMemo(
    () => ({
      ...settings,
      columnOverrides: activeOverrides,
    }),
    [settings, activeOverrides]
  );

  const normalizationResult = useMemo(() => {
    if (!workbook || !activeSheet) return null;
    const sheet = workbook.sheets[activeSheet];
    if (!sheet) return null;
    return normalizeSheet(sheet, fullSettings);
  }, [workbook, activeSheet, fullSettings]);

  const handleFileSelected = async (file: File) => {
    const ext = file.name.toLowerCase();
    if (
      !ext.endsWith('.xlsx') &&
      !ext.endsWith('.xls') &&
      !ext.endsWith('.csv') &&
      !ext.endsWith('.tsv') &&
      !ext.endsWith('.html') &&
      !ext.endsWith('.htm')
    ) {
      setErrorMessage('Unsupported file type. Please upload an .xlsx, .xls, .csv, or HTML table export.');
      return;
    }

    setIsLoading(true);
    setErrorMessage(null);
    setLastExportedFile(null);

    try {
      const parsed = await readSpreadsheetFile(file, 'auto');
      if (parsed.sheetNames.length === 0) {
        setErrorMessage('This workbook has no readable worksheets.');
        return;
      }
      setWorkbook(parsed);
      setActiveSheet(parsed.sheetNames[0]);
      setCsvDelimiter('auto');
      setSheetOverridesMap({});
      setStatusFilter('all');
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to parse spreadsheet file.';
      setErrorMessage(`Could not read "${file.name}": ${msg}`);
    } finally {
      setIsLoading(false);
    }
  };

  const handleLoadSample = () => {
    setErrorMessage(null);
    setLastExportedFile(null);
    const sample = createSampleIndonesianWorkbook();
    setWorkbook(sample);
    setActiveSheet(sample.sheetNames[0]);
    setCsvDelimiter('auto');
    setSheetOverridesMap({});
    setStatusFilter('all');
  };

  const handleSelectSheet = (sheetName: string) => {
    setActiveSheet(sheetName);
    setStatusFilter('all');
    setLastExportedFile(null);
  };

  const handleChangeCsvDelimiter = (nextDelim: CsvDelimiter) => {
    setCsvDelimiter(nextDelim);
    if (!workbook || workbook.fileType !== 'csv' || !workbook.rawCsvText) return;
    const sheetName = workbook.sheetNames[0];
    const { sheet, detectedDelimiter } = parseCsvToSheet(
      workbook.rawCsvText,
      sheetName,
      nextDelim
    );
    setWorkbook({
      ...workbook,
      detectedDelimiter,
      sheets: { [sheetName]: sheet },
    });
    setSheetOverridesMap({});
    setStatusFilter('all');
  };

  const handleUpdateSettings = (patch: Partial<NormalizationSettings>) => {
    setSettings((prev) => ({
      targetFormat: patch.targetFormat ?? prev.targetFormat,
      decimalFormat: patch.decimalFormat ?? prev.decimalFormat,
      includeTotalsRow: patch.includeTotalsRow ?? prev.includeTotalsRow,
      includeConversionLog: patch.includeConversionLog ?? prev.includeConversionLog,
    }));
  };

  const handleSetColumnOverride = (colIndex: number, override: ColumnOverride) => {
    setSheetOverridesMap((prev) => ({
      ...prev,
      [activeSheet]: {
        ...(prev[activeSheet] ?? {}),
        [colIndex]: override,
      },
    }));
  };

  const handleResetColumnOverrides = () => {
    setSheetOverridesMap((prev) => ({
      ...prev,
      [activeSheet]: {},
    }));
  };

  const handleExportExcel = () => {
    if (!workbook || !normalizationResult) return;
    const fileName = downloadFormulaSafeExcel(workbook, normalizationResult, fullSettings);
    setLastExportedFile(fileName);
  };

  const handleCopyTsv = async () => {
    if (!normalizationResult) return;
    const tsv = generateTsv(normalizationResult, fullSettings);
    try {
      await navigator.clipboard.writeText(tsv);
      setCopiedTsv(true);
      window.setTimeout(() => setCopiedTsv(false), 2200);
    } catch {
      // Fallback textarea copy for restricted clipboard permissions
      const ta = document.createElement('textarea');
      ta.value = tsv;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      document.execCommand('copy');
      document.body.removeChild(ta);
      setCopiedTsv(true);
      window.setTimeout(() => setCopiedTsv(false), 2200);
    }
  };

  const handleJumpToWarnings = () => {
    setStatusFilter('warning');
    document.getElementById('preview-section')?.scrollIntoView({ behavior: 'smooth' });
  };

  const handleResetToUpload = () => {
    setWorkbook(null);
    setActiveSheet('');
    setLastExportedFile(null);
    setErrorMessage(null);
  };

  return (
    <div className="min-h-screen bg-[#0B1120] text-slate-100">
      <TopBar
        hasWorkbook={Boolean(workbook && normalizationResult)}
        onExportExcel={handleExportExcel}
        onLoadSample={handleLoadSample}
        onResetToUpload={handleResetToUpload}
      />

      {!workbook || !normalizationResult ? (
        <UploadHero
          onFileSelected={handleFileSelected}
          onLoadSample={handleLoadSample}
          isLoading={isLoading}
          errorMessage={errorMessage}
        />
      ) : (
        <main className="mx-auto max-w-[1400px] px-4 py-6 sm:px-6">
          {/* Hidden file picker for "New File" button in active workbench */}
          <input
            ref={hiddenFileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv,.tsv,.html,.htm"
            className="sr-only"
            aria-label="Choose another spreadsheet file"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) {
                handleFileSelected(f);
                e.target.value = '';
              }
            }}
          />

          <div className="flex flex-col gap-6 lg:flex-row lg:items-start">
            <div className="order-2 w-full shrink-0 lg:order-1 lg:w-[320px]">
              <ConfigSidebar
                settings={fullSettings}
                columns={normalizationResult.columns}
                isCsv={workbook.fileType === 'csv'}
                csvDelimiter={csvDelimiter}
                detectedDelimiter={workbook.detectedDelimiter}
                onUpdateSettings={handleUpdateSettings}
                onSetColumnOverride={handleSetColumnOverride}
                onResetColumnOverrides={handleResetColumnOverrides}
                onChangeCsvDelimiter={handleChangeCsvDelimiter}
              />
            </div>

            <div className="order-1 min-w-0 flex-1 space-y-6 lg:order-2">
              <ValidationSummary
                workbook={workbook}
                activeSheet={activeSheet}
                result={normalizationResult}
                settings={fullSettings}
                copiedTsv={copiedTsv}
                lastExportedFile={lastExportedFile}
                onSelectSheet={handleSelectSheet}
                onCopyTsv={handleCopyTsv}
                onExportExcel={handleExportExcel}
                onChangeFile={() => hiddenFileInputRef.current?.click()}
                onJumpToWarnings={handleJumpToWarnings}
              />

              <PreviewPanel
                result={normalizationResult}
                statusFilter={statusFilter}
                onChangeStatusFilter={setStatusFilter}
              />
            </div>
          </div>
        </main>
      )}

      <footer className="mt-10 border-t border-slate-800/80 py-6">
        <div className="mx-auto flex max-w-[1400px] flex-col items-center justify-between gap-2 px-6 text-xs text-slate-500 sm:flex-row">
          <p>AngkaFix — Client-Side Indonesian Excel Normalizer</p>
          <p>All spreadsheet parsing & .xlsx generation runs locally in your browser.</p>
        </div>
      </footer>
    </div>
  );
}
