import {
  AlertTriangle,
  CheckCircle2,
  Columns3,
  Loader2,
  Plus,
  RotateCcw,
  ScrollText,
  Search,
  Send,
  Trash2,
  XCircle,
} from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import {
  DeliveryLogEntry,
  getColumnLetter,
  PreviewRow,
  TAB_DEFINITIONS,
  TabKey,
} from '../types/sheets';
import { findDuplicateRowIndices } from '../utils/sheetLogic';

interface PreviewTableProps {
  activeTab: TabKey;
  targetTabName: string;
  activeWebhookUrl: string;
  validRowCount: number;
  rows: PreviewRow[];
  isProcessingAi: boolean;
  isSending: boolean;
  onCellChange: (rowId: string, colIdx: number, value: string) => void;
  onDeleteRow: (rowId: string) => void;
  onAddEmptyRow: () => void;
  onRemoveDuplicates: (duplicateIds: Set<string>) => void;
  onClearData: () => void;
  canClearData: boolean;
  autoClearAfterSend: boolean;
  onAutoClearAfterSendChange: (enabled: boolean) => void;
  deliveryLogs: DeliveryLogEntry[];
  onClearDeliveryLogs: () => void;
  onSendToSheets: () => void;
  onLoadSampleAndFill: () => void;
}

export function PreviewTable({
  activeTab,
  targetTabName,
  activeWebhookUrl,
  validRowCount,
  rows,
  isProcessingAi,
  isSending,
  onCellChange,
  onDeleteRow,
  onAddEmptyRow,
  onRemoveDuplicates,
  onClearData,
  canClearData,
  autoClearAfterSend,
  onAutoClearAfterSendChange,
  deliveryLogs,
  onClearDeliveryLogs,
  onSendToSheets,
  onLoadSampleAndFill,
}: PreviewTableProps) {
  const [searchQuery, setSearchQuery] = useState('');
  const [compactColumns, setCompactColumns] = useState(true);

  useEffect(() => {
    setSearchQuery('');
  }, [activeTab]);

  useEffect(() => {
    if (rows.length === 0 && searchQuery !== '') {
      setSearchQuery('');
    }
  }, [rows.length, searchQuery]);

  const def = TAB_DEFINITIONS[activeTab];
  const isWideSchema = def.columns.length > 12;

  const duplicateIndexSet = useMemo(
    () =>
      findDuplicateRowIndices(
        activeTab,
        rows.map((r) => r.cells)
      ),
    [activeTab, rows]
  );

  const duplicateRowIds = useMemo(() => {
    const ids = new Set<string>();
    duplicateIndexSet.forEach((idx) => {
      if (rows[idx]) ids.add(rows[idx].id);
    });
    return ids;
  }, [duplicateIndexSet, rows]);

  const aiFilledCellCount = useMemo(() => {
    let total = 0;
    for (const r of rows) {
      for (const flag of r.aiFilled) {
        if (flag) total++;
      }
    }
    return total;
  }, [rows]);

  // Determine which columns to display (for 33-col HARIAN, user can toggle compact vs all 33 cols)
  const visibleColumnIndices = useMemo(() => {
    if (!isWideSchema || !compactColumns) {
      return def.columns.map((_, idx) => idx);
    }
    const visibleSet = new Set<number>(def.keyColumnIndices);
    for (const r of rows) {
      r.cells.forEach((cell, idx) => {
        if (cell.trim() !== '') visibleSet.add(idx);
      });
    }
    return Array.from(visibleSet).sort((a, b) => a - b);
  }, [isWideSchema, compactColumns, def, rows]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return rows;
    return rows.filter((r) =>
      r.cells.some((cell) => cell.toLowerCase().includes(q))
    );
  }, [rows, searchQuery]);

  const monoSet = useMemo(() => new Set(def.monoColumnIndices), [def]);

  return (
    <section
      aria-label="Tabel Preview Interaktif"
      className="bg-white border border-slate-200 rounded-lg overflow-hidden flex flex-col"
    >
      {/* Preview Toolbar */}
      <div className="px-4 sm:px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
          <h2 className="text-sm font-semibold text-slate-900">
            Tabel Preview Interaktif
          </h2>
          <div className="flex items-center gap-2 text-xs text-slate-500">
            <span className="font-mono tabular-nums text-slate-700 font-medium">
              {rows.length} baris
            </span>
            <span aria-hidden="true">·</span>
            <span className="text-emerald-700 font-medium tabular-nums">
              {aiFilledCellCount} sel diisi AI
            </span>
            <span aria-hidden="true">·</span>
            <span className="truncate max-w-[200px]" title={targetTabName}>
              Tab: {targetTabName}
            </span>
            <span aria-hidden="true" className="hidden sm:inline">·</span>
            <span className="hidden sm:inline text-slate-500">
              {def.webhookSlot === 'WEBHOOK_1' ? 'Webhook 1' : 'Webhook 2'}
            </span>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {/* Search Filter */}
          {rows.length > 0 && (
            <div className="relative">
              <Search
                className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none"
                aria-hidden="true"
              />
              <input
                type="search"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Cari di tabel..."
                aria-label="Cari data di tabel preview"
                className="h-8 pl-8 pr-2.5 w-40 sm:w-48 text-xs bg-slate-50 border border-slate-200 rounded-md text-slate-800 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-700"
              />
            </div>
          )}

          {/* Compact vs All 33 Columns Toggle for HARIAN */}
          {isWideSchema && (
            <button
              type="button"
              onClick={() => setCompactColumns((prev) => !prev)}
              className="h-8 px-2.5 inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md whitespace-nowrap shrink-0"
            >
              <Columns3 className="w-3.5 h-3.5 text-slate-500" aria-hidden="true" />
              {compactColumns
                ? `Tampilkan Semua (${def.columns.length} kol)`
                : `Kolom Utama (${visibleColumnIndices.length})`}
            </button>
          )}

          {/* Add Row */}
          <button
            type="button"
            onClick={onAddEmptyRow}
            className="h-8 px-2.5 inline-flex items-center gap-1 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-md whitespace-nowrap shrink-0"
          >
            <Plus className="w-3.5 h-3.5" aria-hidden="true" />
            Baris
          </button>

          {/* Clear All Input & Preview Data */}
          <button
            type="button"
            onClick={() => {
              setSearchQuery('');
              onClearData();
            }}
            disabled={!canClearData || isSending || isProcessingAi}
            className="h-8 px-2.5 inline-flex items-center gap-1.5 text-xs font-medium text-red-700 bg-white border border-red-200 hover:bg-red-50 hover:border-red-300 disabled:text-slate-400 disabled:border-slate-200 disabled:bg-slate-50 disabled:cursor-not-allowed rounded-md transition-colors whitespace-nowrap shrink-0"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            Clear Data
          </button>

          {/* Primary Send CTA */}
          <button
            type="button"
            onClick={onSendToSheets}
            disabled={isSending || isProcessingAi}
            className={`h-9 px-4 inline-flex items-center gap-2 text-xs sm:text-sm font-semibold rounded-md transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-slate-900 ${
              validRowCount > 0
                ? 'text-white bg-slate-900 hover:bg-slate-800 disabled:bg-slate-200 disabled:text-slate-400'
                : 'text-slate-600 bg-slate-100 hover:bg-slate-200 border border-slate-300 disabled:opacity-50'
            }`}
          >
            {isSending ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" aria-hidden="true" />
                Mengirim...
              </>
            ) : (
              <>
                <Send className="w-3.5 h-3.5" aria-hidden="true" />
                Kirim ke Google Sheets
              </>
            )}
          </button>
        </div>
      </div>

      {/* Exact Active Webhook URL, Target, Tab Name & Payload Row Count (rows.length) Strip */}
      <div
        aria-label="Info Target Pengiriman Webhook"
        className="px-4 sm:px-5 py-2.5 bg-white border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-2 text-xs"
      >
        <div className="flex flex-wrap items-baseline gap-1.5 min-w-0">
          <span className="font-semibold text-slate-700 whitespace-nowrap shrink-0">
            URL Webhook:
          </span>
          {activeWebhookUrl ? (
            <code className="font-mono text-[11px] text-teal-800 bg-teal-50/70 border border-teal-200/80 px-1.5 py-0.5 rounded break-all select-all">
              {activeWebhookUrl}
            </code>
          ) : (
            <span className="font-medium text-red-700">
              URL Webhook kosong / tidak valid — isi di panel pengaturan atas
            </span>
          )}
        </div>
        <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 shrink-0 whitespace-nowrap">
          <span className="font-mono text-[11px] text-slate-600">
            target: <strong className="text-slate-900">{activeTab}</strong>
          </span>
          <span className="text-slate-300" aria-hidden="true">
            ·
          </span>
          <span className="text-slate-600">
            Tab tujuan:{' '}
            <strong className="font-semibold text-slate-900">
              {targetTabName}
            </strong>
          </span>
          <span className="text-slate-300" aria-hidden="true">
            ·
          </span>
          <span
            className={`font-mono tabular-nums font-semibold ${
              validRowCount > 0 ? 'text-teal-800' : 'text-amber-700'
            }`}
          >
            rows.length = {validRowCount} baris
          </span>
          <span className="text-slate-300" aria-hidden="true">
            ·
          </span>
          <span className="font-mono text-[11px] text-slate-600">
            via Server Proxy (Respons Asli)
          </span>
        </div>
      </div>

      {/* Auto-Clear After Send Option Bar */}
      <div className="px-4 sm:px-5 py-2 bg-slate-50/80 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
        <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
          <input
            type="checkbox"
            checked={autoClearAfterSend}
            onChange={(e) => onAutoClearAfterSendChange(e.target.checked)}
            className="w-3.5 h-3.5 rounded accent-teal-700 shrink-0"
          />
          <span>
            Otomatis kosongkan data setelah berhasil kirim ke Google Sheets
          </span>
        </label>
        <span className="text-[11px] text-slate-500 hidden sm:inline">
          Clear Data tetap menjaga Webhook URL &amp; Default User
        </span>
      </div>

      {/* Log Status Pengiriman (Apps Script Response Detail) */}
      <div
        aria-label="Log Status Pengiriman"
        className="px-4 sm:px-5 py-3 bg-slate-50/40 border-b border-slate-200"
      >
        <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <ScrollText
              className="w-3.5 h-3.5 text-slate-600 shrink-0"
              aria-hidden="true"
            />
            <span className="font-semibold text-slate-800">
              Log Status Pengiriman
            </span>
            <span className="text-slate-400" aria-hidden="true">
              ·
            </span>
            <span className="text-[11px] text-slate-500">
              Rute aktif:{' '}
              <span className="font-mono font-medium text-slate-700">
                {def.webhookSlot === 'WEBHOOK_1'
                  ? 'Webhook URL 1 (HIU & Infocom)'
                  : 'Webhook URL 2 (List Harian)'}
              </span>
            </span>
          </div>
          {deliveryLogs.length > 0 && (
            <div className="flex items-center gap-3 text-[11px]">
              <span className="font-mono tabular-nums text-slate-500">
                {deliveryLogs.length} riwayat
              </span>
              <button
                type="button"
                onClick={onClearDeliveryLogs}
                className="text-slate-500 hover:text-red-600 font-medium transition-colors whitespace-nowrap"
              >
                Bersihkan Log
              </button>
            </div>
          )}
        </div>

        {deliveryLogs.length === 0 ? (
          <p className="text-xs text-slate-500 leading-relaxed">
            Belum ada pengiriman pada sesi ini. Respons asli Google Apps Script
            (tab tujuan, jumlah baris masuk, nomor baris{' '}
            <span className="font-mono text-slate-700">startRow</span>, duplikat
            dilewati, atau pesan{' '}
            <span className="font-mono text-slate-700">message</span> jika gagal)
            akan ditampilkan di sini.
          </p>
        ) : (
          <div className="space-y-2">
            {(() => {
              const latest = deliveryLogs[0];
              const isOk = latest.status === 'success';
              return (
                <div
                  className={`rounded-md border p-3 text-xs ${
                    isOk
                      ? 'bg-white border-emerald-200'
                      : 'bg-red-50/60 border-red-200'
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2 pb-2 border-b border-slate-100">
                    <div className="flex flex-wrap items-center gap-2 min-w-0">
                      {isOk ? (
                        <CheckCircle2
                          className="w-4 h-4 text-emerald-600 shrink-0"
                          aria-hidden="true"
                        />
                      ) : (
                        <XCircle
                          className="w-4 h-4 text-red-600 shrink-0"
                          aria-hidden="true"
                        />
                      )}
                      <span
                        className={`font-semibold ${
                          isOk ? 'text-emerald-900' : 'text-red-900'
                        }`}
                      >
                        {isOk
                          ? 'Berhasil Terkirim'
                          : latest.sentRowCount === 0 && !latest.rawResponse
                          ? 'Pengiriman Dibatalkan'
                          : 'Gagal Terkirim'}
                      </span>
                      <span className="text-slate-300" aria-hidden="true">
                        ·
                      </span>
                      <span className="font-mono text-[11px] text-slate-600">
                        target: {latest.target}
                      </span>
                      <span className="text-slate-300" aria-hidden="true">
                        ·
                      </span>
                      <span className="text-[11px] text-slate-600">
                        {latest.webhookLabel}
                      </span>
                    </div>
                    <div className="flex items-center gap-2 text-[11px] font-mono tabular-nums text-slate-500 shrink-0">
                      <span>
                        {latest.httpStatus !== null
                          ? `HTTP ${latest.httpStatus}`
                          : isOk
                          ? 'Mode no-cors'
                          : latest.sentRowCount === 0 && !latest.rawResponse
                          ? 'Validasi (0 baris)'
                          : 'Network Error'}
                      </span>
                      <span aria-hidden="true">·</span>
                      <span>{latest.timestamp}</span>
                    </div>
                  </div>

                  {/* Structured Apps Script Response Metrics */}
                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5 pt-2.5">
                    <div>
                      <span className="block text-[11px] text-slate-500">
                        Tab Tujuan GSheet
                      </span>
                      <span
                        className="font-semibold text-slate-900 block truncate"
                        title={latest.sheetName}
                      >
                        {latest.sheetName}
                      </span>
                    </div>
                    <div>
                      <span className="block text-[11px] text-slate-500">
                        Masuk / Dikirim
                      </span>
                      <span
                        className={`font-mono tabular-nums font-semibold ${
                          isOk && latest.inserted > 0
                            ? 'text-emerald-700'
                            : isOk && latest.inserted === 0
                            ? 'text-amber-700'
                            : 'text-slate-700'
                        }`}
                      >
                        {latest.inserted} / {latest.sentRowCount} baris
                      </span>
                    </div>
                    <div>
                      <span className="block text-[11px] text-slate-500">
                        Nomor Baris (startRow)
                      </span>
                      <span className="font-mono tabular-nums font-semibold text-slate-900">
                        {latest.startRow !== null
                          ? `Baris #${latest.startRow}`
                          : '-'}
                      </span>
                    </div>
                    <div>
                      <span className="block text-[11px] text-slate-500">
                        Duplikat Dilewati
                      </span>
                      <span
                        className={`font-mono tabular-nums font-semibold ${
                          latest.skipped > 0
                            ? 'text-amber-700'
                            : 'text-slate-700'
                        }`}
                      >
                        {latest.skipped} baris
                      </span>
                    </div>
                  </div>

                  {/* Exact Called Webhook URL */}
                  {latest.webhookUrl && (
                    <div className="mt-2.5 flex flex-wrap items-baseline gap-1.5 text-[11px] text-slate-600">
                      <span className="font-semibold text-slate-700 shrink-0">
                        URL Dipanggil:
                      </span>
                      <code className="font-mono text-[11px] text-slate-800 bg-slate-100 px-1.5 py-0.5 rounded break-all select-all">
                        {latest.webhookUrl}
                      </code>
                    </div>
                  )}

                  {/* Apps Script Message */}
                  {latest.message && (
                    <div
                      className={`mt-2.5 px-2.5 py-1.5 rounded text-xs leading-relaxed ${
                        isOk
                          ? 'bg-emerald-50/70 text-emerald-950 border border-emerald-100'
                          : 'bg-red-100/70 text-red-950 border border-red-200 font-medium'
                      }`}
                    >
                      <span className="font-semibold">
                        {isOk ? 'Pesan Apps Script: ' : 'Pesan Error (message): '}
                      </span>
                      {latest.message}
                    </div>
                  )}

                  {/* Raw Response Preview */}
                  {latest.rawResponse && (
                    <div className="mt-2 pt-2 border-t border-slate-100 flex items-baseline gap-2 text-[11px] text-slate-500">
                      <span className="shrink-0 font-medium text-slate-600">
                        Respons asli:
                      </span>
                      <code className="font-mono text-[11px] text-slate-700 bg-slate-100/90 px-1.5 py-0.5 rounded overflow-x-auto max-w-full whitespace-nowrap block">
                        {latest.rawResponse}
                      </code>
                    </div>
                  )}
                </div>
              );
            })()}

            {/* Compact History of Previous Deliveries */}
            {deliveryLogs.length > 1 && (
              <div className="space-y-1 pt-0.5">
                {deliveryLogs.slice(1, 5).map((entry) => (
                  <div
                    key={entry.id}
                    className="flex flex-wrap items-center justify-between gap-2 px-2.5 py-1.5 rounded bg-white border border-slate-200/80 text-[11px] text-slate-600"
                  >
                    <div className="flex flex-wrap items-center gap-2 min-w-0">
                      <span
                        className={`font-mono font-semibold ${
                          entry.status === 'success'
                            ? 'text-emerald-700'
                            : 'text-red-700'
                        }`}
                      >
                        {entry.status === 'success' ? 'OK' : 'GAGAL'}
                      </span>
                      <span className="font-mono text-slate-400">
                        {entry.timestamp}
                      </span>
                      <span className="font-mono text-slate-700">
                        {entry.target} → {entry.sheetName}
                      </span>
                      {entry.status === 'success' ? (
                        <span className="font-mono tabular-nums text-slate-700">
                          +{entry.inserted} brs
                          {entry.startRow !== null
                            ? ` (startRow #${entry.startRow})`
                            : ''}
                          {entry.skipped > 0
                            ? `, ${entry.skipped} duplikat`
                            : ''}
                        </span>
                      ) : (
                        <span className="text-red-700 truncate max-w-[360px]">
                          {entry.message}
                        </span>
                      )}
                    </div>
                    <span className="text-[10px] text-slate-400 font-mono shrink-0">
                      {entry.webhookSlot === 'WEBHOOK_1' ? 'URL 1' : 'URL 2'}
                    </span>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}
      </div>

      {/* Duplicate Warning Bar */}
      {duplicateRowIds.size > 0 && (
        <div className="px-4 sm:px-5 py-2.5 bg-amber-50 border-b border-amber-200 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-900">
          <div className="flex items-center gap-2">
            <AlertTriangle
              className="w-4 h-4 text-amber-600 shrink-0"
              aria-hidden="true"
            />
            <span>
              Terdeteksi{' '}
              <strong className="font-mono tabular-nums">
                {duplicateRowIds.size}
              </strong>{' '}
              baris duplikat (kunci unik:{' '}
              <span className="font-mono font-semibold">
                {def.duplicateKeyLabel}
              </span>
              ).
            </span>
          </div>
          <button
            type="button"
            onClick={() => onRemoveDuplicates(duplicateRowIds)}
            className="h-7 px-3 text-xs font-semibold text-amber-950 bg-amber-200/80 hover:bg-amber-300/80 rounded-md transition-colors whitespace-nowrap"
          >
            Hapus {duplicateRowIds.size} Baris Duplikat
          </button>
        </div>
      )}

      {/* Legend Bar (only when rows exist) */}
      {rows.length > 0 && (
        <div className="px-4 sm:px-5 py-2 bg-slate-50/70 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
          <div className="flex flex-wrap items-center gap-4">
            <span className="inline-flex items-center gap-1.5">
              <span className="w-3 h-3 rounded-xs bg-emerald-50 border border-emerald-300 inline-block" />
              Sel diisi otomatis oleh AI (klik sel untuk mengedit langsung)
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="font-mono text-teal-700 font-semibold">&apos;0</span>
              Leading zero terlindungi saat dikirim ke Google Sheets
            </span>
          </div>
          {searchQuery && (
            <span className="font-mono tabular-nums">
              Menampilkan {filteredRows.length} dari {rows.length} baris
            </span>
          )}
        </div>
      )}

      {/* Loading Skeleton State */}
      {isProcessingAi && rows.length === 0 ? (
        <div className="p-6 space-y-3" aria-busy="true">
          <div className="h-4 w-56 bg-slate-200 rounded animate-pulse" />
          <div className="h-9 w-full bg-slate-100 rounded animate-pulse" />
          <div className="h-9 w-full bg-slate-100 rounded animate-pulse" />
          <div className="h-9 w-full bg-slate-100 rounded animate-pulse" />
        </div>
      ) : rows.length === 0 ? (
        /* Empty State */
        <div className="px-6 py-12 text-center">
          <p className="text-sm font-semibold text-slate-900 mb-1">
            Belum ada baris data di preview {def.shortLabel}
          </p>
          <p className="text-xs text-slate-500 max-w-md mx-auto mb-5 leading-relaxed">
            Tempel teks mentah dari Notepad/WA atau unggah file Excel/CSV di atas,
            lalu klik <strong>Proses &amp; Lengkapi dengan AI</strong> untuk meninjau
            hasil sebelum dikirim ke Google Sheets.
          </p>
          <button
            type="button"
            onClick={onLoadSampleAndFill}
            className="h-9 px-4 text-xs font-medium text-teal-800 bg-teal-50 hover:bg-teal-100 border border-teal-200 rounded-md transition-colors whitespace-nowrap"
          >
            Muat Contoh Data {def.shortLabel}
          </button>
        </div>
      ) : (
        /* High-Density Operational Data Grid */
        <div className="overflow-x-auto max-h-[540px] ops-scroll">
          <table className="w-full border-collapse text-left">
            <thead className="sticky top-0 z-20 bg-slate-100 border-b border-slate-200">
              <tr>
                <th
                  scope="col"
                  className="sticky left-0 z-30 bg-slate-100 px-2.5 py-2 text-[11px] font-mono font-semibold text-slate-500 border-r border-slate-200 w-16 text-center whitespace-nowrap"
                >
                  #
                </th>
                {visibleColumnIndices.map((colIdx) => {
                  const colName = def.columns[colIdx];
                  const isWideTextCol =
                    colName === 'Detail Masalah' ||
                    colName === 'Inbound Note' ||
                    colName === 'Remark/Outbond Note' ||
                    colName === 'Masalah';
                  const isCompactCol =
                    colName === 'Time' ||
                    colName === 'No' ||
                    colName === 'WeekNum' ||
                    colName === 'DefAction' ||
                    colName === 'Next_Dept' ||
                    colName === 'First Respond';

                  return (
                    <th
                      key={colIdx}
                      scope="col"
                      className={`px-2.5 py-2 text-xs font-semibold text-slate-700 border-r border-slate-200 last:border-r-0 whitespace-nowrap ${
                        isWideTextCol
                          ? 'min-w-[210px]'
                          : isCompactCol
                          ? 'min-w-[108px]'
                          : 'min-w-[136px]'
                      }`}
                    >
                      <span className="font-mono text-[10px] font-medium text-slate-400 mr-1.5">
                        {getColumnLetter(colIdx)}
                      </span>
                      {colName}
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200 text-xs">
              {filteredRows.map((row, displayIdx) => {
                const isDup = duplicateRowIds.has(row.id);
                const actualIdx = rows.findIndex((r) => r.id === row.id);

                return (
                  <tr
                    key={row.id}
                    className={`group ${
                      isDup
                        ? 'bg-amber-50/70 hover:bg-amber-50'
                        : 'bg-white hover:bg-slate-50/80'
                    }`}
                  >
                    {/* Sticky Row Index + Delete Action */}
                    <td
                      className={`sticky left-0 z-10 px-2 py-1 border-r border-slate-200 text-center whitespace-nowrap ${
                        isDup
                          ? 'bg-amber-50 group-hover:bg-amber-100/70'
                          : 'bg-slate-50/90 group-hover:bg-slate-100'
                      }`}
                    >
                      <div className="flex items-center justify-center gap-1.5">
                        <span className="font-mono tabular-nums text-[11px] text-slate-500 w-5 text-right">
                          {actualIdx + 1}
                        </span>
                        <button
                          type="button"
                          onClick={() => onDeleteRow(row.id)}
                          aria-label={`Hapus baris ${actualIdx + 1}`}
                          title={`Hapus baris ${displayIdx + 1}`}
                          className="p-1 text-slate-400 hover:text-red-600 rounded transition-colors"
                        >
                          <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                        </button>
                      </div>
                      {row.sourceSheet && (
                        <div
                          title={`Dari sheet ${row.sourceSheet}`}
                          className="text-[10px] font-mono text-slate-400 leading-none mt-0.5 truncate max-w-[64px] mx-auto"
                        >
                          {row.sourceSheet}
                        </div>
                      )}
                      {isDup && (
                        <div className="text-[10px] font-semibold text-amber-800 leading-none mt-0.5">
                          Duplikat
                        </div>
                      )}
                    </td>

                    {/* Editable Cells */}
                    {visibleColumnIndices.map((colIdx) => {
                      const val = row.cells[colIdx] ?? '';
                      const isAi = Boolean(row.aiFilled[colIdx]);
                      const hasLeadingZero = /^0\d+$/.test(val.trim());
                      const isMono = monoSet.has(colIdx);

                      return (
                        <td
                          key={colIdx}
                          className={`p-0 border-r border-slate-200 last:border-r-0 relative align-middle ${
                            isAi ? 'bg-emerald-50/90' : ''
                          }`}
                        >
                          <div className="flex items-center">
                            <input
                              type="text"
                              value={val}
                              onChange={(e) =>
                                onCellChange(row.id, colIdx, e.target.value)
                              }
                              aria-label={`Baris ${actualIdx + 1} ${def.columns[colIdx]}`}
                              className={`w-full h-9 px-2.5 text-xs bg-transparent focus:bg-white focus:outline-none focus:ring-2 focus:ring-inset focus:ring-teal-700 ${
                                isMono ? 'font-mono tabular-nums' : 'font-sans'
                              } ${
                                isAi
                                  ? 'text-emerald-950 font-medium pr-8'
                                  : hasLeadingZero
                                  ? 'text-slate-800 pr-7'
                                  : 'text-slate-800'
                              }`}
                            />
                            {isAi && (
                              <span
                                title="Diisi otomatis oleh AI — edit langsung jika perlu"
                                className="pointer-events-none absolute right-1.5 top-1/2 -translate-y-1/2 text-[10px] font-mono font-semibold text-emerald-700 bg-emerald-100/90 px-1 rounded-xs"
                              >
                                AI
                              </span>
                            )}
                            {!isAi && hasLeadingZero && (
                              <span
                                title="Akan dikirim dengan tanda petik (') untuk menjaga angka 0 di depan"
                                className="pointer-events-none absolute right-1.5 top-1/2 -translate-y-1/2 text-[10px] font-mono text-teal-700"
                              >
                                &apos;0
                              </span>
                            )}
                          </div>
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </section>
  );
}
