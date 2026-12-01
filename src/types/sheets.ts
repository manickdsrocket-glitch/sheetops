export const DEFAULT_WEBHOOK_URL_1 =
  'https://script.google.com/macros/s/AKfycbwS4mECqFu8k_jur3Gklk-pFxz0BfC7-9lHmq7bm84LD1PC5otZ7U9unEgQIa0A7BC_/exec';
export const DEFAULT_WEBHOOK_URL_2 =
  'https://script.google.com/macros/s/AKfycbzIT_mXu0-kqtC3Xn6k71cN6_DX_9m2dARMzN24HOtwhpE6kLf8Q1XSTqisM2Dyduqb/exec';

export type TabKey = 'NTT' | 'HARIAN' | 'HIU' | 'INFOCOM';
export type WebhookSlot = 'WEBHOOK_1' | 'WEBHOOK_2';

export const HARIAN_TAB_OPTIONS = [
  'List Case Manual 2',
  'List Case Manual',
] as const;

export type HarianTabName = (typeof HARIAN_TAB_OPTIONS)[number];

export const INDONESIAN_MONTHS = [
  { value: 1, label: 'Januari' },
  { value: 2, label: 'Februari' },
  { value: 3, label: 'Maret' },
  { value: 4, label: 'April' },
  { value: 5, label: 'Mei' },
  { value: 6, label: 'Juni' },
  { value: 7, label: 'Juli' },
  { value: 8, label: 'Agustus' },
  { value: 9, label: 'September' },
  { value: 10, label: 'Oktober' },
  { value: 11, label: 'November' },
  { value: 12, label: 'Desember' },
] as const;

export interface TabDefinition {
  key: TabKey;
  label: string;
  shortLabel: string;
  description: string;
  defaultTabName: string;
  webhookSlot: WebhookSlot;
  webhookLabel: string;
  duplicateKeyLabel: string;
  columns: readonly string[];
  monoColumnIndices: readonly number[];
  keyColumnIndices: readonly number[];
  autoFillRulesSummary: readonly string[];
}

export const TAB_DEFINITIONS: Record<TabKey, TabDefinition> = {
  NTT: {
    key: 'NTT',
    label: 'NTT OUT & QUA',
    shortLabel: 'NTT OUT & QUA',
    description:
      '10 kolom A–J ke GSheet List Incoming TA 2026 (URL 2) dengan penukaran otomatis ACC/NTT ID.',
    defaultTabName: 'NTT OUT & QUA',
    webhookSlot: 'WEBHOOK_2',
    webhookLabel: 'Webhook URL 2 (List Incoming TA 2026)',
    duplicateKeyLabel: 'InputBy + Account',
    columns: [
      'Date',
      'InputBy',
      'NTT ID',
      'Account',
      'Incoming Channel',
      'Detail Masalah',
      'Inbound Note',
      'DefAction',
      'Next_Dept',
      'Remark/Outbond Note',
    ],
    monoColumnIndices: [0, 2, 3],
    keyColumnIndices: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9],
    autoFillRulesSummary: [
      'Kirim ke Webhook URL 2 — GSheet List Incoming TA 2026',
      'Anti-duplikat berdasarkan kombinasi InputBy + Account (Account sama dengan InputBy berbeda tetap di-input)',
      'Tukar otomatis kolom ACC & NTT ID, bersihkan \\t / spasi, buang kolom kanan Remark',
      'Date & InputBy otomatis diisi (koreksi tanggal tertukar dari nama sheet)',
      'Incoming Channel = "OFM", Inbound Note = "Ticket Verify", DefAction = "Done", Next_Dept = "FCR"',
      'Remark/Outbond Note diisi ringkasan penyelesaian AI (atau "Done update")',
    ],
  },
  HARIAN: {
    key: 'HARIAN',
    label: 'List Case Manual (Harian / WFM)',
    shortLabel: 'List Case Manual',
    description:
      '33 kolom A–AG ke GSheet List Incoming TA 2026 (URL 2), memetakan 9 kolom WFM ke F–N.',
    defaultTabName: 'List Case Manual 2',
    webhookSlot: 'WEBHOOK_2',
    webhookLabel: 'Webhook URL 2 (List Incoming TA 2026)',
    duplicateKeyLabel: 'InputBy + Account',
    columns: [
      'Date',
      'Time',
      'Input Date',
      'InputBy',
      'WO_ID',
      'Account',
      'Incoming Channel',
      'Detail Masalah',
      'Inbound Note',
      'First Respond',
      'DefAction',
      'Next_Dept',
      'TTID',
      'Remark/Outbond Note',
      'Scope',
      'No',
      'WeekNum',
      'Kategori',
      'Subkategori',
      'Masalah',
      'CUST_ACCT',
      'OFFERNUM',
      'FIBERNODE',
      'SCA',
      'Branch',
      'Contractor',
      'Job Type',
      'Job Task',
      'SCH Date',
      'SCH Time',
      'Installer',
      'UPD Installer',
      'RA_TEAM',
    ],
    monoColumnIndices: [0, 1, 2, 4, 5, 12, 15, 16, 20, 21, 28, 29],
    keyColumnIndices: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 16],
    autoFillRulesSummary: [
      'Kirim ke Webhook URL 2 — GSheet List Incoming TA 2026',
      'Anti-duplikat berdasarkan kombinasi InputBy + Account (Account sama dengan InputBy berbeda tetap di-input)',
      'Petakan 9 kolom WFM (Account s.d. Remark) ke Kolom F–N, sisanya "" hingga AG',
      'Date & Input Date dari tanggal sheet/header, Time jam sekarang (HH:mm), InputBy Default User',
      'Incoming Channel = "WFM", First Respond = "-", DefAction = "Done", Next_Dept = "FCR" (atau "NOC")',
      'WeekNum otomatis dari tanggal, Remark/Outbond Note diringkas AI jika kosong',
    ],
  },
  HIU: {
    key: 'HIU',
    label: 'Update HIU',
    shortLabel: 'Update HIU',
    description:
      '5 kolom ke GSheet Update HIU & Aktivasi Infocom (URL 1) dengan ekstraksi AI dari Notepad/WA/Excel.',
    defaultTabName: 'Update HIU',
    webhookSlot: 'WEBHOOK_1',
    webhookLabel: 'Webhook URL 1 (Update HIU & Aktivasi Infocom)',
    duplicateKeyLabel: 'Acc + User',
    columns: ['Date', 'Acc', 'Form ID', 'Site ID', 'User'],
    monoColumnIndices: [0, 1, 2, 3],
    keyColumnIndices: [0, 1, 2, 3, 4],
    autoFillRulesSummary: [
      'Kirim ke Webhook URL 1 — GSheet Update HIU & Aktivasi Infocom',
      'Anti-duplikat berdasarkan kombinasi Acc + User (Acc sama dengan User berbeda tetap di-input)',
      'AI mengekstrak Acc, Form ID, dan Site ID dari teks bebas Notepad / WA / Excel',
      'Date & User kosong otomatis diisi dari Header sebagai tanda HIU selesai diupdate',
      'Angka berawalan 0 pada Site ID / Acc dijaga dengan tanda petik tunggal (\')',
    ],
  },
  INFOCOM: {
    key: 'INFOCOM',
    label: 'Aktivasi Infocom',
    shortLabel: 'Aktivasi Infocom',
    description:
      '5 kolom ke GSheet Update HIU & Aktivasi Infocom (URL 1) dengan perapian otomatis Acc LN, Acc Infocom & Site ID.',
    defaultTabName: 'Aktivasi Infocom',
    webhookSlot: 'WEBHOOK_1',
    webhookLabel: 'Webhook URL 1 (Update HIU & Aktivasi Infocom)',
    duplicateKeyLabel: 'Acc LN + User',
    columns: ['Tanggal', 'Acc LN', 'Acc Infocom', 'Site ID', 'User'],
    monoColumnIndices: [0, 1, 2, 3],
    keyColumnIndices: [0, 1, 2, 3, 4],
    autoFillRulesSummary: [
      'Kirim ke Webhook URL 1 — GSheet Update HIU & Aktivasi Infocom',
      'Anti-duplikat berdasarkan kombinasi Acc LN + User (Acc LN sama dengan User berbeda tetap di-input)',
      'AI merapikan Acc LN, Acc Infocom, dan Site ID dari teks mentah Notepad / WA',
      'Tanggal & User kosong otomatis diisi dari Header',
      'Angka berawalan 0 pada Site ID / Acc dijaga saat dikirim ke Google Sheets',
    ],
  },
};

export const TAB_ORDER: readonly TabKey[] = ['NTT', 'HARIAN', 'HIU', 'INFOCOM'];

export interface PreviewRow {
  id: string;
  cells: string[];
  aiFilled: boolean[];
  sourceSheet?: string;
}

export interface GlobalDefaults {
  user: string;
  date: string;
  time?: string;
}

export interface SheetInspection {
  sheetName: string;
  day: number | null;
  isEmpty: boolean;
  dataRowCount: number;
  route: TabKey | 'UNKNOWN';
  sheetDate: string | null;
  ignoredReason?: string;
}

export interface WebhookPayload {
  target: TabKey;
  tabName: string;
  rows: string[][];
}

export interface DeliveryLogEntry {
  id: string;
  timestamp: string;
  target: TabKey;
  requestedTabName: string;
  sheetName: string;
  webhookSlot: WebhookSlot;
  webhookLabel: string;
  webhookUrl: string;
  status: 'success' | 'error';
  httpStatus: number | null;
  sentRowCount: number;
  inserted: number;
  startRow: number | null;
  skipped: number;
  message: string;
  rawResponse: string;
}

export interface AiAutoFillRequest {
  tabKey: TabKey;
  rawText: string;
  existingRows: string[][];
  defaults: GlobalDefaults;
  autoFillEnabled: boolean;
}

export interface AiAutoFillResponse {
  rows: string[][];
  aiFilled: boolean[][];
  summary: string;
  aiUsed: boolean;
}

export function getColumnLetter(index: number): string {
  let result = '';
  let n = index;
  while (n >= 0) {
    result = String.fromCharCode((n % 26) + 65) + result;
    n = Math.floor(n / 26) - 1;
  }
  return result;
}
