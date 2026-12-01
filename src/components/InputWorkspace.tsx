import {
  ArrowRightLeft,
  CalendarRange,
  ClipboardPaste,
  FileSpreadsheet,
  FileUp,
  Loader2,
  RotateCcw,
  Sparkles,
  TableProperties,
  Trash2,
  X,
} from 'lucide-react';
import { ChangeEvent, DragEvent, useMemo, useRef, useState } from 'react';
import {
  SheetInspection,
  TAB_DEFINITIONS,
  TabKey,
} from '../types/sheets';
import { ParsedWorkbook } from '../utils/excelParser';

interface InputWorkspaceProps {
  activeTab: TabKey;
  rawText: string;
  onRawTextChange: (text: string) => void;
  onLoadSample: () => void;
  workbook: ParsedWorkbook | null;
  sheetInspections: SheetInspection[];
  selectedSheetNames: string[];
  fromDay: number;
  toDay: number;
  onDateRangeChange: (fromDay: number, toDay: number) => void;
  onToggleSheetSelection: (sheetName: string) => void;
  onSelectAllValidSheets: () => void;
  onImportSelectedSheets: () => void;
  onFileUpload: (file: File) => void;
  onClearWorkbook: () => void;
  mappingNote: string | null;
  isProcessingAi: boolean;
  onProcessWithAi: () => void;
  onLoadDirectToTable: () => void;
  onClearData: () => void;
  hasInputOrRows: boolean;
  canClearData: boolean;
}

const ROUTE_SHORT_LABEL: Record<TabKey | 'UNKNOWN', string> = {
  NTT: 'NTT',
  HARIAN: 'WFM',
  HIU: 'HIU',
  INFOCOM: 'Infocom',
  UNKNOWN: 'Tab aktif',
};

export function InputWorkspace({
  activeTab,
  rawText,
  onRawTextChange,
  onLoadSample,
  workbook,
  sheetInspections,
  selectedSheetNames,
  fromDay,
  toDay,
  onDateRangeChange,
  onToggleSheetSelection,
  onSelectAllValidSheets,
  onImportSelectedSheets,
  onFileUpload,
  onClearWorkbook,
  mappingNote,
  isProcessingAi,
  onProcessWithAi,
  onLoadDirectToTable,
  onClearData,
  hasInputOrRows,
  canClearData,
}: InputWorkspaceProps) {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const def = TAB_DEFINITIONS[activeTab];
  const lineCount = rawText
    .split(/\r?\n/)
    .filter((line) => line.trim().length > 0).length;

  const selectedSet = useMemo(
    () => new Set(selectedSheetNames),
    [selectedSheetNames]
  );

  const validSheets = useMemo(
    () => sheetInspections.filter((s) => !s.isEmpty),
    [sheetInspections]
  );

  const ignoredEmptySheets = useMemo(
    () => sheetInspections.filter((s) => s.isEmpty),
    [sheetInspections]
  );

  // Show checkboxes for sheets inside the selected date range plus any manually checked or non-dated sheets
  const sheetsInRange = useMemo(() => {
    const minD = Math.min(fromDay, toDay);
    const maxD = Math.max(fromDay, toDay);
    return validSheets.filter((s) => {
      if (s.day === null) return true;
      return (s.day >= minD && s.day <= maxD) || selectedSet.has(s.sheetName);
    });
  }, [validSheets, fromDay, toDay, selectedSet]);

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      onFileUpload(file);
    }
    e.target.value = '';
  };

  const handleDragOver = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = () => {
    setIsDragging(false);
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      onFileUpload(file);
    }
  };

  return (
    <section
      aria-label="Area Input Data"
      className="bg-white border border-slate-200 rounded-lg overflow-hidden"
    >
      {/* Dual Input Split Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-12 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
        {/* Left: Notepad / WA Paste Textarea */}
        <div className="lg:col-span-6 p-4 sm:p-5 flex flex-col">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-2.5">
            <label
              htmlFor="notepad-paste-input"
              className="text-sm font-semibold text-slate-900 flex items-center gap-2 whitespace-nowrap"
            >
              <ClipboardPaste
                className="w-4 h-4 text-teal-700 shrink-0"
                aria-hidden="true"
              />
              Paste Notepad / Chat WA
            </label>
            <div className="flex items-center gap-3 text-xs whitespace-nowrap">
              <span className="font-mono tabular-nums text-slate-500 whitespace-nowrap">
                {lineCount} baris teks
              </span>
              <button
                type="button"
                onClick={onLoadSample}
                className="text-teal-700 hover:text-teal-800 font-medium underline-offset-2 hover:underline whitespace-nowrap"
              >
                Isi Contoh Data
              </button>
              {rawText.trim().length > 0 && (
                <button
                  type="button"
                  onClick={() => onRawTextChange('')}
                  className="text-slate-500 hover:text-red-600 inline-flex items-center gap-1 whitespace-nowrap"
                  aria-label="Bersihkan teks paste"
                >
                  <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                  Hapus
                </button>
              )}
            </div>
          </div>

          <textarea
            id="notepad-paste-input"
            value={rawText}
            onChange={(e) => onRawTextChange(e.target.value)}
            rows={6}
            placeholder={
              activeTab === 'HARIAN'
                ? 'Tempel teks mentah dari Notepad, chat WA, atau baris tab-separated untuk List Case Manual...'
                : activeTab === 'NTT'
                ? 'Tempel daftar tiket NTT ID, Account, dan catatan kendala dari Notepad / WA...'
                : activeTab === 'HIU'
                ? 'Tempel laporan bebas Update HIU (Acc, Form ID, Site ID) dari Notepad / WA...'
                : 'Tempel daftar Aktivasi Infocom (Acc LN, Acc Infocom, Site ID) dari Notepad / WA...'
            }
            className="w-full flex-1 min-h-[140px] p-3 text-xs sm:text-sm font-mono leading-relaxed bg-slate-50 border border-slate-200 rounded-md text-slate-800 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15 resize-y"
          />
        </div>

        {/* Right: Multi-Sheet Excel Upload + Date Range Filter + Smart Router */}
        <div className="lg:col-span-6 p-4 sm:p-5 flex flex-col justify-between bg-slate-50/40">
          <div>
            <div className="flex flex-wrap items-center justify-between gap-2 mb-2.5">
              <span className="text-sm font-semibold text-slate-900 flex items-center gap-2 whitespace-nowrap">
                <FileSpreadsheet
                  className="w-4 h-4 text-teal-700 shrink-0"
                  aria-hidden="true"
                />
                Upload Excel Multi-Sheet / CSV
              </span>
              <span className="text-xs text-slate-500 font-mono whitespace-nowrap">
                .xlsx · .xls · .csv
              </span>
            </div>

            <div
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
              className={`border border-dashed rounded-md p-3.5 transition-colors ${
                isDragging
                  ? 'border-teal-600 bg-teal-50/60'
                  : 'border-slate-300 bg-white hover:border-slate-400'
              }`}
            >
              <input
                ref={fileInputRef}
                id="excel-file-upload"
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleFileChange}
                className="sr-only"
              />

              {!workbook ? (
                <div className="flex flex-col items-center text-center py-3">
                  <FileUp
                    className="w-6 h-6 text-slate-400 mb-2"
                    aria-hidden="true"
                  />
                  <p className="text-xs text-slate-600 mb-2.5">
                    Unggah file multi-sheet per tanggal (misal{' '}
                    <span className="font-mono text-slate-800">
                      03, 27 NTT, 27 WFM, 29 WFM
                    </span>
                    )
                  </p>
                  <button
                    type="button"
                    onClick={() => fileInputRef.current?.click()}
                    className="h-8 px-3.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-md transition-colors whitespace-nowrap"
                  >
                    Pilih File Excel / CSV
                  </button>
                  <p className="text-[11px] text-slate-500 mt-2">
                    Deteksi otomatis User (<span className="font-mono">WorkLog &lt;nama&gt;</span>),
                    Bulan target, &amp; Smart Router NTT/WFM
                  </p>
                </div>
              ) : (
                <div className="space-y-3">
                  {/* Uploaded File Header */}
                  <div className="flex items-start justify-between gap-2 pb-2.5 border-b border-slate-100">
                    <div className="min-w-0">
                      <p
                        className="text-xs font-semibold text-slate-900 truncate"
                        title={workbook.fileName}
                      >
                        {workbook.fileName}
                      </p>
                      <p className="text-[11px] text-slate-500 font-mono tabular-nums mt-0.5">
                        {validSheets.length} sheet berisi data
                        {ignoredEmptySheets.length > 0
                          ? ` · ${ignoredEmptySheets.length} sheet kosong diabaikan (${ignoredEmptySheets
                              .map((s) => s.sheetName)
                              .join(', ')})`
                          : ''}
                      </p>
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      <button
                        type="button"
                        onClick={() => fileInputRef.current?.click()}
                        className="h-7 px-2.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md whitespace-nowrap"
                      >
                        Ganti File
                      </button>
                      <button
                        type="button"
                        onClick={onClearWorkbook}
                        aria-label="Hapus file Excel yang diunggah"
                        className="h-7 w-7 inline-flex items-center justify-center text-slate-400 hover:text-red-600 rounded-md border border-slate-200 bg-white"
                      >
                        <X className="w-3.5 h-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  </div>

                  {/* Date Range Filter: Dari Tanggal [1-31] Sampai Tanggal [1-31] */}
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex flex-wrap items-center gap-2 text-xs">
                      <CalendarRange
                        className="w-3.5 h-3.5 text-teal-700 shrink-0"
                        aria-hidden="true"
                      />
                      <label
                        htmlFor="filter-from-day"
                        className="font-medium text-slate-700 whitespace-nowrap"
                      >
                        Dari Tanggal
                      </label>
                      <input
                        id="filter-from-day"
                        type="number"
                        min={1}
                        max={31}
                        value={fromDay}
                        onChange={(e) => {
                          const v = Math.max(
                            1,
                            Math.min(31, Number(e.target.value) || 1)
                          );
                          onDateRangeChange(v, toDay);
                        }}
                        className="w-14 h-7 px-2 text-xs font-mono tabular-nums text-center bg-slate-50 border border-slate-300 rounded focus:bg-white focus:outline-none focus:border-teal-700"
                      />
                      <label
                        htmlFor="filter-to-day"
                        className="font-medium text-slate-700 whitespace-nowrap"
                      >
                        Sampai Tanggal
                      </label>
                      <input
                        id="filter-to-day"
                        type="number"
                        min={1}
                        max={31}
                        value={toDay}
                        onChange={(e) => {
                          const v = Math.max(
                            1,
                            Math.min(31, Number(e.target.value) || 31)
                          );
                          onDateRangeChange(fromDay, v);
                        }}
                        className="w-14 h-7 px-2 text-xs font-mono tabular-nums text-center bg-slate-50 border border-slate-300 rounded focus:bg-white focus:outline-none focus:border-teal-700"
                      />
                    </div>

                    <button
                      type="button"
                      onClick={onSelectAllValidSheets}
                      className="text-[11px] font-medium text-teal-700 hover:text-teal-800 hover:underline whitespace-nowrap"
                    >
                      Pilih Semua (1–31)
                    </button>
                  </div>

                  {/* Sheet Checkboxes in Range */}
                  <div className="max-h-32 overflow-y-auto ops-scroll border border-slate-200 rounded-md bg-slate-50/70 p-2">
                    {sheetsInRange.length === 0 ? (
                      <p className="text-xs text-slate-500 text-center py-2">
                        Tidak ada sheet pada rentang tanggal {fromDay}–{toDay}.
                      </p>
                    ) : (
                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
                        {sheetsInRange.map((sheet) => {
                          const checked = selectedSet.has(sheet.sheetName);
                          return (
                            <label
                              key={sheet.sheetName}
                              className={`flex items-center justify-between gap-2 px-2 py-1.5 rounded border text-xs cursor-pointer transition-colors ${
                                checked
                                  ? 'bg-teal-50/80 border-teal-300 text-slate-900'
                                  : 'bg-white border-slate-200 text-slate-600 hover:border-slate-300'
                              }`}
                            >
                              <span className="flex items-center gap-2 min-w-0">
                                <input
                                  type="checkbox"
                                  checked={checked}
                                  onChange={() =>
                                    onToggleSheetSelection(sheet.sheetName)
                                  }
                                  className="w-3.5 h-3.5 rounded accent-teal-700 shrink-0"
                                />
                                <span className="font-mono font-medium truncate">
                                  {sheet.sheetName}
                                </span>
                              </span>
                              <span className="text-[11px] font-mono tabular-nums text-slate-500 whitespace-nowrap shrink-0">
                                {ROUTE_SHORT_LABEL[sheet.route]} ·{' '}
                                {sheet.dataRowCount} brs
                              </span>
                            </label>
                          );
                        })}
                      </div>
                    )}
                  </div>

                  {/* Smart Router Import Action */}
                  <div className="flex items-center justify-between gap-2 pt-0.5">
                    <span className="text-[11px] text-slate-500 font-mono tabular-nums">
                      {selectedSheetNames.length} sheet dicentang
                    </span>
                    <button
                      type="button"
                      onClick={onImportSelectedSheets}
                      disabled={selectedSheetNames.length === 0}
                      className="h-8 px-3 inline-flex items-center gap-1.5 text-xs font-semibold text-teal-900 bg-teal-50 hover:bg-teal-100 border border-teal-300 disabled:opacity-40 rounded-md transition-colors whitespace-nowrap shrink-0"
                    >
                      <ArrowRightLeft className="w-3.5 h-3.5" aria-hidden="true" />
                      Impor &amp; Arahkan ({selectedSheetNames.length} Sheet)
                    </button>
                  </div>
                </div>
              )}
            </div>
          </div>

          {mappingNote && (
            <p className="mt-2.5 text-xs text-slate-600 leading-relaxed">
              {mappingNote}
            </p>
          )}
        </div>
      </div>

      {/* Bottom Action Strip */}
      <div className="px-4 sm:px-5 py-3 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
        <p className="text-xs text-slate-600">
          Target aktif:{' '}
          <span className="font-semibold text-slate-900">{def.shortLabel}</span>{' '}
          <span aria-hidden="true">·</span>{' '}
          <span className="font-mono tabular-nums">{def.columns.length} kolom</span>{' '}
          <span aria-hidden="true">·</span>{' '}
          <span>{def.webhookLabel}</span>
        </p>

        <div className="flex flex-wrap items-center gap-2.5">
          {rawText.trim().length > 0 && (
            <button
              type="button"
              onClick={onLoadDirectToTable}
              disabled={isProcessingAi}
              className="h-9 px-3.5 inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 disabled:opacity-50 rounded-md transition-colors whitespace-nowrap shrink-0"
            >
              <TableProperties className="w-3.5 h-3.5" aria-hidden="true" />
              Muat Langsung (Tanpa AI)
            </button>
          )}

          <button
            type="button"
            onClick={onClearData}
            disabled={!canClearData || isProcessingAi}
            className="h-9 px-3.5 inline-flex items-center gap-1.5 text-xs font-medium text-red-700 bg-white border border-red-200 hover:bg-red-50 hover:border-red-300 disabled:text-slate-400 disabled:border-slate-200 disabled:bg-slate-50 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            Clear Data
          </button>

          <button
            type="button"
            onClick={onProcessWithAi}
            disabled={isProcessingAi || !hasInputOrRows}
            className="h-9 px-4 inline-flex items-center gap-2 text-xs sm:text-sm font-semibold text-white bg-teal-700 hover:bg-teal-800 disabled:bg-slate-300 disabled:text-slate-500 rounded-md transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700"
          >
            {isProcessingAi ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" aria-hidden="true" />
                Memproses dengan Gemini AI...
              </>
            ) : (
              <>
                <Sparkles className="w-4 h-4" aria-hidden="true" />
                Proses &amp; Lengkapi dengan AI
              </>
            )}
          </button>
        </div>
      </div>
    </section>
  );
}
