import {
  Calendar,
  CheckCircle2,
  Link2,
  Loader2,
  RotateCcw,
  Settings2,
  User,
  Wifi,
  XCircle,
} from 'lucide-react';
import { useState } from 'react';
import {
  DEFAULT_WEBHOOK_URL_1,
  DEFAULT_WEBHOOK_URL_2,
  HARIAN_TAB_OPTIONS,
  HarianTabName,
  INDONESIAN_MONTHS,
  TAB_DEFINITIONS,
  TabKey,
} from '../types/sheets';
import { normalizeAppsScriptUrl } from '../utils/sheetLogic';

interface ConfigBarProps {
  activeTab: TabKey;
  webhookUrl1: string;
  onWebhookUrl1Change: (url: string) => void;
  webhookUrl2: string;
  onWebhookUrl2Change: (url: string) => void;
  defaultUser: string;
  onDefaultUserChange: (user: string) => void;
  targetMonth: number;
  onTargetMonthChange: (month: number) => void;
  targetYear: number;
  onTargetYearChange: (year: number) => void;
  autoFillEnabled: boolean;
  onAutoFillEnabledChange: (enabled: boolean) => void;
  harianTabName: HarianTabName;
  onHarianTabNameChange: (name: HarianTabName) => void;
  detectedUserNotice: string | null;
  detectedMonthNotice: string | null;
}

export function ConfigBar({
  activeTab,
  webhookUrl1,
  onWebhookUrl1Change,
  webhookUrl2,
  onWebhookUrl2Change,
  defaultUser,
  onDefaultUserChange,
  targetMonth,
  onTargetMonthChange,
  targetYear,
  onTargetYearChange,
  autoFillEnabled,
  onAutoFillEnabledChange,
  harianTabName,
  onHarianTabNameChange,
  detectedUserNotice,
  detectedMonthNotice,
}: ConfigBarProps) {
  const [showWebhookPanel, setShowWebhookPanel] = useState(true);
  const [testingSlot, setTestingSlot] = useState<'1' | '2' | null>(null);
  const [testResults, setTestResults] = useState<
    Record<'1' | '2', { ok: boolean; message: string } | null>
  >({ '1': null, '2': null });
  const activeSlot = TAB_DEFINITIONS[activeTab].webhookSlot;

  const handleTestWebhook = async (slot: '1' | '2', rawUrl: string) => {
    setTestingSlot(slot);
    setTestResults((prev) => ({ ...prev, [slot]: null }));
    try {
      const cleanUrl = normalizeAppsScriptUrl(rawUrl);
      if (!cleanUrl) {
        setTestResults((prev) => ({
          ...prev,
          [slot]: {
            ok: false,
            message: 'URL Webhook kosong atau tidak valid.',
          },
        }));
        return;
      }

      const res = await fetch(cleanUrl, {
        method: 'GET',
      });

      const text = await res.text();
      let parsed: { ok?: boolean; status?: string; message?: string } | null =
        null;
      try {
        parsed = JSON.parse(text);
      } catch {
        parsed = null;
      }

      if (!res.ok) {
        setTestResults((prev) => ({
          ...prev,
          [slot]: {
            ok: false,
            message: `HTTP ${res.status} saat mengakses webhook.`,
          },
        }));
        return;
      }

      if (parsed) {
        const isOk = parsed.ok !== false && parsed.status !== 'error';
        setTestResults((prev) => ({
          ...prev,
          [slot]: {
            ok: isOk,
            message:
              parsed.message ||
              (isOk
                ? 'Webhook online & mengembalikan JSON valid.'
                : 'Webhook merespons error.'),
          },
        }));
        return;
      }

      const looksLikeHtml = /<!doctype html|<html/i.test(text);
      setTestResults((prev) => ({
        ...prev,
        [slot]: {
          ok: !looksLikeHtml,
          message: looksLikeHtml
            ? 'Webhook mengembalikan halaman HTML (kemungkinan halaman login/izin akses Google).'
            : text.slice(0, 180) || 'Respons diterima.',
        },
      }));
    } catch (err: unknown) {
      setTestResults((prev) => ({
        ...prev,
        [slot]: {
          ok: false,
          message:
            err instanceof Error
              ? `${err.message} (Cek juga apakah akses Apps Script sudah "Anyone" dan tidak terblokir CORS.)`
              : 'Gagal mengetes koneksi Webhook.',
        },
      }));
    } finally {
      setTestingSlot(null);
    }
  };

  return (
    <section
      aria-label="Pengaturan Global dan Koneksi Webhook"
      className="bg-white border-b border-slate-200 px-4 sm:px-6 py-3.5"
    >
      {/* Top Global Header Settings Row */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:flex lg:flex-wrap lg:items-end gap-3.5">
        {/* 1. Default InputBy / User */}
        <div className="min-w-0 lg:min-w-[210px] lg:flex-1 lg:max-w-[260px]">
          <div className="flex items-center justify-between gap-2 mb-1 min-w-0">
            <label
              htmlFor="global-default-user"
              className="text-xs font-medium text-slate-700 flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <User
                className="w-3.5 h-3.5 text-slate-400 shrink-0"
                aria-hidden="true"
              />
              Default InputBy / User
            </label>
            {detectedUserNotice && (
              <span
                title={detectedUserNotice}
                className="text-[11px] font-medium text-teal-700 truncate min-w-0"
              >
                {detectedUserNotice}
              </span>
            )}
          </div>
          <input
            id="global-default-user"
            type="text"
            value={defaultUser}
            onChange={(e) => onDefaultUserChange(e.target.value)}
            placeholder="misal: aanri atau npamungkas"
            className="w-full h-9 px-3 text-sm bg-white border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15"
          />
        </div>

        {/* 2. Bulan & Tahun Target */}
        <div className="min-w-0 lg:w-64 shrink-0">
          <div className="flex items-center justify-between gap-2 mb-1 min-w-0">
            <span className="text-xs font-medium text-slate-700 flex items-center gap-1.5 whitespace-nowrap shrink-0">
              <Calendar
                className="w-3.5 h-3.5 text-slate-400 shrink-0"
                aria-hidden="true"
              />
              Bulan &amp; Tahun Target
            </span>
            {detectedMonthNotice && (
              <span
                title={detectedMonthNotice}
                className="text-[11px] font-medium text-teal-700 truncate min-w-0"
              >
                {detectedMonthNotice}
              </span>
            )}
          </div>
          <div className="flex items-center gap-1.5">
            <select
              id="global-target-month"
              aria-label="Bulan Target"
              value={targetMonth}
              onChange={(e) => onTargetMonthChange(Number(e.target.value))}
              className="flex-1 min-w-0 h-9 px-2.5 text-sm bg-white border border-slate-300 rounded-md text-slate-900 focus:outline-none focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15"
            >
              {INDONESIAN_MONTHS.map((m) => (
                <option key={m.value} value={m.value}>
                  {m.label}
                </option>
              ))}
            </select>
            <input
              id="global-target-year"
              aria-label="Tahun Target"
              type="number"
              min={2020}
              max={2035}
              value={targetYear}
              onChange={(e) => {
                const val = Number(e.target.value);
                if (!Number.isNaN(val) && val > 0) onTargetYearChange(val);
              }}
              className="w-24 h-9 px-2.5 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-md text-slate-900 focus:outline-none focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15"
            />
          </div>
        </div>

        {/* Tab 2 (HARIAN) Target Sheet Dropdown */}
        {activeTab === 'HARIAN' && (
          <div className="lg:w-48 shrink-0">
            <label
              htmlFor="harian-tab-select"
              className="text-xs font-medium text-slate-700 block mb-1 whitespace-nowrap"
            >
              Tab Tujuan Google Sheets
            </label>
            <select
              id="harian-tab-select"
              value={harianTabName}
              onChange={(e) =>
                onHarianTabNameChange(e.target.value as HarianTabName)
              }
              className="w-full h-9 px-2.5 text-sm bg-white border border-slate-300 rounded-md text-slate-900 focus:outline-none focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15"
            >
              {HARIAN_TAB_OPTIONS.map((opt) => (
                <option key={opt} value={opt}>
                  {opt}
                </option>
              ))}
            </select>
          </div>
        )}

        {/* 3. Toggle Auto-Fill Status Selesai */}
        <div className="sm:col-span-2 lg:col-span-1 flex items-center gap-2.5 h-9 px-3 rounded-md border border-slate-200 bg-slate-50/70 shrink-0">
          <input
            id="toggle-autofill-done"
            type="checkbox"
            checked={autoFillEnabled}
            onChange={(e) => onAutoFillEnabledChange(e.target.checked)}
            className="w-4 h-4 rounded accent-teal-700 cursor-pointer shrink-0"
          />
          <label
            htmlFor="toggle-autofill-done"
            className="text-xs font-medium text-slate-800 cursor-pointer select-none truncate"
          >
            Auto-Fill Status Selesai pada Kolom Kosong
          </label>
        </div>

        {/* Webhook Settings Disclosure Toggle */}
        <div className="sm:col-span-2 lg:col-span-1 lg:ml-auto flex items-center shrink-0">
          <button
            type="button"
            aria-expanded={showWebhookPanel}
            onClick={() => setShowWebhookPanel((prev) => !prev)}
            className="w-full sm:w-auto h-9 px-3 inline-flex items-center justify-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 bg-white border border-slate-200 hover:border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0"
          >
            <Settings2 className="w-3.5 h-3.5" aria-hidden="true" />
            {showWebhookPanel ? 'Sembunyikan Webhook' : 'Koneksi 2 Webhook'}
          </button>
        </div>
      </div>

      {/* 2 Separate Webhook URLs Settings Panel */}
      {showWebhookPanel && (
        <div className="mt-3 pt-3 border-t border-slate-100 grid grid-cols-1 xl:grid-cols-2 gap-3">
          {/* Webhook URL 1 — GSheet HIU & Infocom */}
          <div className="flex flex-col gap-1 min-w-0">
            <div className="flex items-center justify-between gap-2">
              <label
                htmlFor="webhook-url-1-input"
                className="text-xs font-medium text-slate-700 flex items-center gap-1.5 truncate"
              >
                <Link2
                  className="w-3.5 h-3.5 text-slate-400 shrink-0"
                  aria-hidden="true"
                />
                Webhook URL 1 — GSheet Update HIU &amp; Aktivasi Infocom
              </label>
              <span
                className={`text-[11px] whitespace-nowrap shrink-0 ${
                  activeSlot === 'WEBHOOK_1'
                    ? 'font-semibold text-teal-700'
                    : 'text-slate-400'
                }`}
              >
                {activeSlot === 'WEBHOOK_1'
                  ? 'Aktif untuk tab ini'
                  : 'Update HIU · Aktivasi Infocom'}
              </span>
            </div>
            <div className="flex items-center gap-1.5 min-w-0">
              <input
                id="webhook-url-1-input"
                type="text"
                inputMode="url"
                spellCheck={false}
                value={webhookUrl1}
                onChange={(e) => {
                  onWebhookUrl1Change(e.target.value);
                  if (testResults['1']) {
                    setTestResults((prev) => ({ ...prev, '1': null }));
                  }
                }}
                onPaste={(e) => {
                  const pasted = e.clipboardData.getData('text');
                  const cleaned = normalizeAppsScriptUrl(pasted);
                  if (cleaned && cleaned !== pasted) {
                    e.preventDefault();
                    onWebhookUrl1Change(cleaned);
                  }
                }}
                onBlur={(e) => {
                  const normalized = normalizeAppsScriptUrl(e.target.value);
                  if (normalized && normalized !== e.target.value) {
                    onWebhookUrl1Change(normalized);
                  } else if (
                    e.target.value.trim() === '' &&
                    e.target.value !== ''
                  ) {
                    onWebhookUrl1Change('');
                  }
                }}
                placeholder="https://script.google.com/macros/s/.../exec (Update HIU & Aktivasi Infocom)"
                className={`flex-1 min-w-0 h-8 px-2.5 text-xs font-mono border rounded-md text-slate-700 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15 ${
                  activeSlot === 'WEBHOOK_1'
                    ? 'bg-teal-50/40 border-teal-300'
                    : 'bg-slate-50 border-slate-200'
                }`}
              />
              <button
                type="button"
                onClick={() => handleTestWebhook('1', webhookUrl1)}
                disabled={testingSlot === '1' || !webhookUrl1.trim()}
                className="h-8 px-2.5 inline-flex items-center gap-1 text-[11px] font-medium text-teal-800 hover:bg-teal-50 border border-teal-200 disabled:opacity-50 rounded-md bg-white whitespace-nowrap shrink-0"
                title="Tes koneksi Webhook URL 1 (cek apakah aktif atau meminta login Google)"
              >
                {testingSlot === '1' ? (
                  <Loader2 className="w-3 h-3 animate-spin" aria-hidden="true" />
                ) : (
                  <Wifi className="w-3 h-3" aria-hidden="true" />
                )}
                Tes
              </button>
              {webhookUrl1 !== DEFAULT_WEBHOOK_URL_1 && (
                <button
                  type="button"
                  onClick={() => {
                    onWebhookUrl1Change(DEFAULT_WEBHOOK_URL_1);
                    setTestResults((prev) => ({ ...prev, '1': null }));
                  }}
                  className="h-8 px-2 inline-flex items-center gap-1 text-[11px] font-medium text-slate-600 hover:text-slate-900 border border-slate-200 rounded-md bg-white whitespace-nowrap shrink-0"
                  title="Kembalikan ke Webhook URL 1 default"
                >
                  <RotateCcw className="w-3 h-3" aria-hidden="true" />
                  Reset
                </button>
              )}
            </div>
            {testResults['1'] && (
              <p
                className={`text-[11px] leading-snug flex items-start gap-1.5 mt-0.5 ${
                  testResults['1'].ok ? 'text-emerald-700' : 'text-red-700'
                }`}
              >
                {testResults['1'].ok ? (
                  <CheckCircle2
                    className="w-3.5 h-3.5 shrink-0 mt-0.5"
                    aria-hidden="true"
                  />
                ) : (
                  <XCircle
                    className="w-3.5 h-3.5 shrink-0 mt-0.5"
                    aria-hidden="true"
                  />
                )}
                <span>{testResults['1'].message}</span>
              </p>
            )}
          </div>

          {/* Webhook URL 2 — GSheet List Incoming TA 2026 */}
          <div className="flex flex-col gap-1 min-w-0">
            <div className="flex items-center justify-between gap-2">
              <label
                htmlFor="webhook-url-2-input"
                className="text-xs font-medium text-slate-700 flex items-center gap-1.5 truncate"
              >
                <Link2
                  className="w-3.5 h-3.5 text-slate-400 shrink-0"
                  aria-hidden="true"
                />
                Webhook URL 2 — GSheet List Incoming TA 2026
              </label>
              <span
                className={`text-[11px] whitespace-nowrap shrink-0 ${
                  activeSlot === 'WEBHOOK_2'
                    ? 'font-semibold text-teal-700'
                    : 'text-slate-400'
                }`}
              >
                {activeSlot === 'WEBHOOK_2'
                  ? 'Aktif untuk tab ini'
                  : 'NTT OUT & QUA · List Case Manual'}
              </span>
            </div>
            <div className="flex items-center gap-1.5 min-w-0">
              <input
                id="webhook-url-2-input"
                type="text"
                inputMode="url"
                spellCheck={false}
                value={webhookUrl2}
                onChange={(e) => {
                  onWebhookUrl2Change(e.target.value);
                  if (testResults['2']) {
                    setTestResults((prev) => ({ ...prev, '2': null }));
                  }
                }}
                onPaste={(e) => {
                  const pasted = e.clipboardData.getData('text');
                  const cleaned = normalizeAppsScriptUrl(pasted);
                  if (cleaned && cleaned !== pasted) {
                    e.preventDefault();
                    onWebhookUrl2Change(cleaned);
                  }
                }}
                onBlur={(e) => {
                  const normalized = normalizeAppsScriptUrl(e.target.value);
                  if (normalized && normalized !== e.target.value) {
                    onWebhookUrl2Change(normalized);
                  } else if (
                    e.target.value.trim() === '' &&
                    e.target.value !== ''
                  ) {
                    onWebhookUrl2Change('');
                  }
                }}
                placeholder="https://script.google.com/macros/s/.../exec (List Incoming TA 2026)"
                className={`flex-1 min-w-0 h-8 px-2.5 text-xs font-mono border rounded-md text-slate-700 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:border-teal-700 focus:ring-2 focus:ring-teal-700/15 ${
                  activeSlot === 'WEBHOOK_2'
                    ? 'bg-teal-50/40 border-teal-300'
                    : 'bg-slate-50 border-slate-200'
                }`}
              />
              <button
                type="button"
                onClick={() => handleTestWebhook('2', webhookUrl2)}
                disabled={testingSlot === '2' || !webhookUrl2.trim()}
                className="h-8 px-2.5 inline-flex items-center gap-1 text-[11px] font-medium text-teal-800 hover:bg-teal-50 border border-teal-200 disabled:opacity-50 rounded-md bg-white whitespace-nowrap shrink-0"
                title="Tes koneksi Webhook URL 2 (cek apakah aktif atau meminta login Google)"
              >
                {testingSlot === '2' ? (
                  <Loader2 className="w-3 h-3 animate-spin" aria-hidden="true" />
                ) : (
                  <Wifi className="w-3 h-3" aria-hidden="true" />
                )}
                Tes
              </button>
              {webhookUrl2 !== DEFAULT_WEBHOOK_URL_2 && (
                <button
                  type="button"
                  onClick={() => {
                    onWebhookUrl2Change(DEFAULT_WEBHOOK_URL_2);
                    setTestResults((prev) => ({ ...prev, '2': null }));
                  }}
                  className="h-8 px-2 inline-flex items-center gap-1 text-[11px] font-medium text-slate-600 hover:text-slate-900 border border-slate-200 rounded-md bg-white whitespace-nowrap shrink-0"
                  title="Kembalikan ke Webhook URL 2 default"
                >
                  <RotateCcw className="w-3 h-3" aria-hidden="true" />
                  Reset
                </button>
              )}
            </div>
            {testResults['2'] && (
              <p
                className={`text-[11px] leading-snug flex items-start gap-1.5 mt-0.5 ${
                  testResults['2'].ok ? 'text-emerald-700' : 'text-red-700'
                }`}
              >
                {testResults['2'].ok ? (
                  <CheckCircle2
                    className="w-3.5 h-3.5 shrink-0 mt-0.5"
                    aria-hidden="true"
                  />
                ) : (
                  <XCircle
                    className="w-3.5 h-3.5 shrink-0 mt-0.5"
                    aria-hidden="true"
                  />
                )}
                <span>{testResults['2'].message}</span>
              </p>
            )}
          </div>
        </div>
      )}
    </section>
  );
}