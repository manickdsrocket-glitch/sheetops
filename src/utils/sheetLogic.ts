import {
  TAB_DEFINITIONS,
  type GlobalDefaults,
  type SheetInspection,
  type TabKey,
  type WebhookPayload,
  type WebhookSlot,
} from '../types/sheets.ts';

/**
 * Formats a Date into M/D/YYYY (Google Sheets operational default).
 */
export function formatTodayMDYYYY(date: Date = new Date()): string {
  return `${date.getMonth() + 1}/${date.getDate()}/${date.getFullYear()}`;
}

/**
 * Builds M/D/YYYY from target month/year using today's day (clamped to valid month day).
 */
export function buildDefaultDateForMonthYear(
  targetMonth: number,
  targetYear: number,
  referenceDate: Date = new Date()
): string {
  const maxDay = new Date(targetYear, targetMonth, 0).getDate();
  const day = Math.min(referenceDate.getDate(), maxDay);
  return `${targetMonth}/${day}/${targetYear}`;
}

/**
 * Formats a Date into 24-hour HH:mm.
 */
export function formatCurrentTimeHHmm(date: Date = new Date()): string {
  const hh = String(date.getHours()).padStart(2, '0');
  const mm = String(date.getMinutes()).padStart(2, '0');
  return `${hh}:${mm}`;
}

/**
 * Cleans tabs (\t), newlines (\n/\r), non-breaking spaces, and redundant whitespace inside cells/headers.
 */
export function cleanCellWhitespace(value: unknown): string {
  return String(value ?? '').replace(/\s+/g, ' ').trim();
}

/**
 * Cleans Excel header names with `.replace(/\s+/g, ' ').trim()` (handling e.g. `Date\n\n`
 * and `Account \n(Jika WO Sameday/Data tidak terbaca)`).
 */
export function cleanHeaderName(value: unknown): string {
  return String(value ?? '').replace(/\s+/g, ' ').trim();
}

/**
 * Parses M/D/YYYY, YYYY-MM-DD, or DD/MM/YYYY into a Date.
 */
export function parseFlexibleDate(dateStr: string): Date | null {
  const clean = cleanCellWhitespace(dateStr);
  if (!clean) return null;

  // YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = clean.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return new Date(year, month - 1, day);
    }
  }

  // M/D/YYYY or D/M/YYYY (also supports hyphens)
  const slashMatch = clean.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/);
  if (slashMatch) {
    const a = Number(slashMatch[1]);
    const b = Number(slashMatch[2]);
    let year = Number(slashMatch[3]);
    if (year < 100) year += 2000;

    let month = a;
    let day = b;
    if (a > 12 && b <= 12) {
      day = a;
      month = b;
    }

    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return new Date(year, month - 1, day);
    }
  }

  return null;
}

/**
 * Fixes swapped day/month dates from Excel cells using the sheet's day number + Target Month & Year.
 * Example: On sheet "03" with Target Month = 11 (November) & Year = 2026:
 *  - "2026-03-11" (Excel read 03/11 as March 11) -> corrected to "11/3/2026"
 *  - "3/11/2026" -> corrected to "11/3/2026"
 *  - "" -> "11/3/2026"
 */
export function correctSwappedDate(
  rawDateCell: string,
  sheetDay: number | null,
  targetMonth: number,
  targetYear: number
): { date: string; wasCorrected: boolean } {
  const clean = cleanCellWhitespace(rawDateCell);

  if (sheetDay === null) {
    if (!clean) return { date: '', wasCorrected: false };
    const parsed = parseFlexibleDate(clean);
    if (!parsed) return { date: clean, wasCorrected: false };
    return {
      date: `${parsed.getMonth() + 1}/${parsed.getDate()}/${parsed.getFullYear()}`,
      wasCorrected: false,
    };
  }

  const expectedDate = `${targetMonth}/${sheetDay}/${targetYear}`;
  if (!clean) {
    return { date: expectedDate, wasCorrected: false };
  }

  // Inspect raw numeric tokens to detect swapped month & day
  const isoMatch = clean.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]);
    const d = Number(isoMatch[3]);
    // Exact swapped match (e.g. 2026-03-11 when targetMonth=11, sheetDay=3)
    if (m === sheetDay && d === targetMonth && m !== d) {
      return { date: expectedDate, wasCorrected: true };
    }
    // Wrong month vs targetMonth while sheet explicitly names the day
    if (m !== targetMonth || d !== sheetDay || y !== targetYear) {
      return { date: expectedDate, wasCorrected: true };
    }
    return { date: expectedDate, wasCorrected: false };
  }

  const slashMatch = clean.match(
    /^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})(?:[T\s].*)?$/
  );
  if (slashMatch) {
    const a = Number(slashMatch[1]);
    const b = Number(slashMatch[2]);
    let y = Number(slashMatch[3]);
    if (y < 100) y += 2000;

    // Already exact M/D/YYYY matching targetMonth & sheetDay
    if (a === targetMonth && b === sheetDay && y === targetYear) {
      return { date: expectedDate, wasCorrected: false };
    }
    // Swapped D/M/YYYY (e.g., 3/11/2026 in November sheet 03)
    if (a === sheetDay && b === targetMonth) {
      return { date: expectedDate, wasCorrected: true };
    }
    // Any other mismatch against the sheet's authoritative date
    return { date: expectedDate, wasCorrected: true };
  }

  return { date: expectedDate, wasCorrected: true };
}

/**
 * Computes Google Sheets / Excel WEEKNUM(date, 1) (week 1 starts Jan 1, Sunday starts new week).
 */
export function calculateWeekNum(dateStr: string): string {
  const parsed = parseFlexibleDate(dateStr);
  if (!parsed) return '';

  const yearStart = new Date(parsed.getFullYear(), 0, 1);
  const diffMs =
    Date.UTC(parsed.getFullYear(), parsed.getMonth(), parsed.getDate()) -
    Date.UTC(yearStart.getFullYear(), 0, 1);
  const dayOfYear = Math.floor(diffMs / 86_400_000) + 1;
  const jan1Weekday = yearStart.getDay();
  const weekNum = Math.ceil((dayOfYear + jan1Weekday) / 7);
  return String(weekNum);
}

/**
 * Auto-detects user name if filename starts with "WorkLog <nama>" or "Work Log <nama>".
 */
export function detectUserFromFilename(filename: string): string | null {
  const baseName = filename
    .trim()
    .replace(/^.*[/\\]/, '')
    .replace(/\.[^.]+$/, '');

  const match = baseName.match(/^work\s*log[\s_-]+([a-zA-Z0-9._-]+)/i);
  if (!match || !match[1]) return null;

  const rawToken = match[1].trim();
  const cleanUser = rawToken.split(/[_-]/)[0]?.trim() || rawToken;
  return cleanUser || null;
}

const MONTH_PATTERNS: Array<{ month: number; regex: RegExp }> = [
  { month: 1, regex: /\b(januari|january|jan)\b/i },
  { month: 2, regex: /\b(februari|february|feb)\b/i },
  { month: 3, regex: /\b(maret|march|mar)\b/i },
  { month: 4, regex: /\b(april|apr)\b/i },
  { month: 5, regex: /\b(mei|may)\b/i },
  { month: 6, regex: /\b(juni|june|jun)\b/i },
  { month: 7, regex: /\b(juli|july|jul)\b/i },
  { month: 8, regex: /\b(agustus|august|agus|agu|aug)\b/i },
  { month: 9, regex: /\b(september|sept|sep)\b/i },
  { month: 10, regex: /\b(oktober|october|okt|oct)\b/i },
  { month: 11, regex: /\b(november|nov)\b/i },
  { month: 12, regex: /\b(desember|december|des|dec)\b/i },
];

/**
 * Auto-detects target month (1-12) and optional 4-digit year from filename (e.g. "WorkLog aanri November 2026.xlsx").
 */
export function detectMonthYearFromFilename(filename: string): {
  month: number | null;
  year: number | null;
} {
  const normalized = filename
    .replace(/^.*[/\\]/, '')
    .replace(/\.[^.]+$/, '')
    .replace(/[_-]+/g, ' ');

  let month: number | null = null;
  for (const entry of MONTH_PATTERNS) {
    if (entry.regex.test(normalized)) {
      month = entry.month;
      break;
    }
  }

  const yearMatch = normalized.match(/\b(20\d{2})\b/);
  const year = yearMatch ? Number(yearMatch[1]) : null;

  return { month, year };
}

/**
 * Extracts day number (1-31) from sheet names like "03", "27 NTT", "27 WFM", "29 NTT".
 * Explicitly ignores generic sheet names like "Sheet1", "Sheet3".
 */
export function extractSheetDateDay(sheetName: string): number | null {
  const clean = sheetName.trim();
  if (!clean) return null;
  // Ignore default empty sheet names like Sheet1, Sheet2, Sheet3
  if (/^sheet\s*\d*$/i.test(clean)) return null;

  // Leading day number: "03", "27 NTT", "29 WFM", "06-NTT", "24_WFM"
  const leadingMatch = clean.match(/^0?([1-9]|[12]\d|3[01])(?:\b|[\s_-]|$)/);
  if (leadingMatch) {
    const day = Number(leadingMatch[1]);
    if (day >= 1 && day <= 31) return day;
  }

  // Fallback pattern like "Tgl 27" or "NTT 27"
  const secondaryMatch = clean.match(/(?:^|[\s_-])(?:tgl\s*)?0?([1-9]|[12]\d|3[01])(?:\b|$)/i);
  if (secondaryMatch) {
    const day = Number(secondaryMatch[1]);
    if (day >= 1 && day <= 31) return day;
  }

  return null;
}

/**
 * Preserves leading zeros when sending numeric ID strings to Google Sheets
 * by prefixing a single apostrophe (') on digit-only strings starting with '0'.
 */
export function preserveLeadingZero(value: string): string {
  const str = String(value ?? '');
  const trimmed = str.trim();
  if (!trimmed) return '';
  if (/^'0\d+$/.test(trimmed)) return trimmed;
  if (/^0\d+$/.test(trimmed)) {
    return `'${trimmed}`;
  }
  return str;
}

/**
 * Detects whether a case note / problem description indicates escalation to NOC.
 */
export function mentionsNocEscalation(text: string): boolean {
  const normalized = text.trim();
  if (!normalized) return false;
  return (
    /(eskalasi|escalat\w*|lempar|forward|oper|assign|lanjut|kirim|ke|to|tim|ticket)\s*(ke|to)?\s*\bnoc\b/i.test(
      normalized
    ) ||
    /\bnoc\b.{0,25}(eskalasi|escalat\w*|handle|tindak|follow)/i.test(normalized)
  );
}

export function normalizeHeader(value: unknown): string {
  return cleanHeaderName(value)
    .replace(/\([^)]*\)?/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase()
    .replace(/[\s/_.:-]+/g, '');
}

/**
 * Checks whether a mapped operational row contains at least one required identifier
 * (dropping blank/template ghost rows that lack ACC / NTT ID / Account / Inbound Note).
 */
export function hasRequiredRowIdentifier(tabKey: TabKey, row: string[]): boolean {
  const cell = (idx: number) => cleanCellWhitespace(row[idx] ?? '');
  if (tabKey === 'NTT') {
    // Must have NTT ID (col 2) OR Account/ACC (col 3)
    return Boolean(cell(2) || cell(3));
  }
  if (tabKey === 'HARIAN') {
    // Must have Account (col 5), WO_ID (col 4), TTID (col 12), CUST_ACCT (col 20), Detail Masalah (col 7), or Inbound Note (col 8)
    return Boolean(
      cell(5) || cell(4) || cell(12) || cell(20) || cell(7) || cell(8)
    );
  }
  if (tabKey === 'HIU') {
    // Must have Acc (col 1), Form ID (col 2), or Site ID (col 3)
    return Boolean(cell(1) || cell(2) || cell(3));
  }
  // INFOCOM: must have Acc LN (col 1), Acc Infocom (col 2), or Site ID (col 3)
  return Boolean(cell(1) || cell(2) || cell(3));
}

/**
 * Infers target month/year from workbook dated sheets when filename omits the month name
 * (e.g., sheet "03" containing "2026-03-11" and sheet "04" containing "2026-04-11" -> month 11, year 2026).
 */
export function inferTargetMonthYearFromWorkbook(
  sheetNames: string[],
  sheetsData: Record<string, unknown[][]>
): { month: number | null; year: number | null } {
  const monthVotes = new Map<number, number>();
  const yearVotes = new Map<number, number>();

  for (const sheetName of sheetNames) {
    const day = extractSheetDateDay(sheetName);
    if (day === null) continue;
    const rawAoA = sheetsData[sheetName] ?? [];
    const nonEmpty = rawAoA
      .map((r) => (Array.isArray(r) ? r.map(cleanCellWhitespace) : []))
      .filter((r) => r.some((c) => c !== ''));
    if (nonEmpty.length < 2) continue;

    // Find Date column index if present
    const headerNorms = nonEmpty[0].map(normalizeHeader);
    const dateColIdx = headerNorms.findIndex(
      (h) => h === 'date' || h === 'tanggal' || h === 'tgl'
    );
    if (dateColIdx === -1) continue;

    for (let i = 1; i < Math.min(nonEmpty.length, 8); i++) {
      const val = nonEmpty[i][dateColIdx] ?? '';
      if (!val) continue;

      const iso = val.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$/);
      if (iso) {
        const y = Number(iso[1]);
        const m = Number(iso[2]);
        const d = Number(iso[3]);
        if (y >= 2020 && y <= 2099) {
          yearVotes.set(y, (yearVotes.get(y) ?? 0) + 1);
        }
        // Swapped date like 2026-03-11 on sheet "03" -> real month is d (11)
        if (m === day && d >= 1 && d <= 12 && d !== m) {
          monthVotes.set(d, (monthVotes.get(d) ?? 0) + 2);
        } else if (d === day && m >= 1 && m <= 12) {
          monthVotes.set(m, (monthVotes.get(m) ?? 0) + 1);
        }
        continue;
      }

      const slash = val.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})(?:[T\s].*)?$/);
      if (slash) {
        const a = Number(slash[1]);
        const b = Number(slash[2]);
        let y = Number(slash[3]);
        if (y < 100) y += 2000;
        if (y >= 2020 && y <= 2099) {
          yearVotes.set(y, (yearVotes.get(y) ?? 0) + 1);
        }
        if (a === day && b >= 1 && b <= 12 && a !== b) {
          monthVotes.set(b, (monthVotes.get(b) ?? 0) + 2);
        } else if (b === day && a >= 1 && a <= 12) {
          monthVotes.set(a, (monthVotes.get(a) ?? 0) + 1);
        }
      }
    }
  }

  let bestMonth: number | null = null;
  let bestMonthScore = 0;
  monthVotes.forEach((score, m) => {
    if (score > bestMonthScore) {
      bestMonthScore = score;
      bestMonth = m;
    }
  });

  let bestYear: number | null = null;
  let bestYearScore = 0;
  yearVotes.forEach((score, y) => {
    if (score > bestYearScore) {
      bestYearScore = score;
      bestYear = y;
    }
  });

  return { month: bestMonth, year: bestYear };
}

const HARIAN_HEADER_ALIASES: Record<string, number> = {
  date: 0,
  tanggal: 0,
  tgl: 0,
  time: 1,
  jam: 1,
  waktu: 1,
  inputdate: 2,
  tglinput: 2,
  inputby: 3,
  user: 3,
  agent: 3,
  woid: 4,
  wo: 4,
  account: 5,
  acc: 5,
  noaccount: 5,
  incomingchannel: 6,
  channel: 6,
  detailmasalah: 7,
  detail: 7,
  inboundnote: 8,
  inbound: 8,
  firstrespond: 9,
  firstresponse: 9,
  defaction: 10,
  action: 10,
  nextdept: 11,
  dept: 11,
  ttid: 12,
  tt: 12,
  remarkoutbondnote: 13,
  remarkoutboundnote: 13,
  remark: 13,
  outbondnote: 13,
  outboundnote: 13,
  scope: 14,
  no: 15,
  weeknum: 16,
  week: 16,
  kategori: 17,
  subkategori: 18,
  masalah: 19,
  custacct: 20,
  offernum: 21,
  fibernode: 22,
  sca: 23,
  branch: 24,
  contractor: 25,
  jobtype: 26,
  jobtask: 27,
  schdate: 28,
  schtime: 29,
  installer: 30,
  updinstaller: 31,
  rateam: 32,
};

const NTT_HEADER_ALIASES: Record<string, number> = {
  date: 0,
  tanggal: 0,
  tgl: 0,
  inputby: 1,
  user: 1,
  agent: 1,
  nttid: 2,
  ntt: 2,
  nontt: 2,
  idntt: 2,
  account: 3,
  acc: 3,
  noacc: 3,
  custacc: 3,
  incomingchannel: 4,
  channel: 4,
  detailmasalah: 5,
  detail: 5,
  inboundnote: 6,
  inbound: 6,
  defaction: 7,
  action: 7,
  nextdept: 8,
  dept: 8,
  remarkoutbondnote: 9,
  remarkoutboundnote: 9,
  remark: 9,
  outbondnote: 9,
  outboundnote: 9,
};

const HIU_HEADER_ALIASES: Record<string, number> = {
  date: 0,
  tanggal: 0,
  tgl: 0,
  acc: 1,
  account: 1,
  noacc: 1,
  formid: 2,
  form: 2,
  idform: 2,
  siteid: 3,
  site: 3,
  idsite: 3,
  user: 4,
  inputby: 4,
  pic: 4,
};

const INFOCOM_HEADER_ALIASES: Record<string, number> = {
  tanggal: 0,
  date: 0,
  tgl: 0,
  accln: 1,
  accountln: 1,
  ln: 1,
  accinfocom: 2,
  accountinfocom: 2,
  infocom: 2,
  siteid: 3,
  site: 3,
  idsite: 3,
  user: 4,
  inputby: 4,
  pic: 4,
};

function getHeaderAliases(tabKey: TabKey): Record<string, number> {
  switch (tabKey) {
    case 'HARIAN':
      return HARIAN_HEADER_ALIASES;
    case 'NTT':
      return NTT_HEADER_ALIASES;
    case 'HIU':
      return HIU_HEADER_ALIASES;
    case 'INFOCOM':
      return INFOCOM_HEADER_ALIASES;
  }
}

export function normalizeRowLength(cells: string[], targetLength: number): string[] {
  const out = new Array<string>(targetLength).fill('');
  for (let i = 0; i < Math.min(cells.length, targetLength); i++) {
    out[i] = cleanCellWhitespace(cells[i]);
  }
  return out;
}

/**
 * Smart Router Otomatis: Detects whether a sheet belongs to NTT, HARIAN (WFM), HIU, or INFOCOM.
 */
export function detectSheetRoute(
  sheetName: string,
  rawAoA: unknown[][]
): TabKey | 'UNKNOWN' {
  const cleanedRows = rawAoA
    .map((r) => (Array.isArray(r) ? r.map(cleanCellWhitespace) : []))
    .filter((r) => r.some((cell) => cell !== ''));

  if (cleanedRows.length === 0) return 'UNKNOWN';

  const headerNorms = cleanedRows[0].map(normalizeHeader);
  const headerSet = new Set(headerNorms);

  // 1. Check explicit Infocom / HIU headers first
  if (headerSet.has('accln') || headerSet.has('accinfocom')) {
    return 'INFOCOM';
  }
  if (headerSet.has('formid') || headerSet.has('idform')) {
    return 'HIU';
  }

  // 2. Check explicit NTT structure: contains NTT ID header (e.g., Date | InputBy | ACC | NTT ID | ...)
  const hasNttHeader =
    headerSet.has('nttid') ||
    headerSet.has('ntt') ||
    headerSet.has('nontt') ||
    headerSet.has('idntt');
  if (hasNttHeader) {
    return 'NTT';
  }

  // 3. Check explicit WFM / HARIAN structure:
  //    starts with Account | Incoming Channel | Detail Masalah OR has WO_ID / First Respond / TTID
  const startsWithAccount =
    headerNorms[0] === 'account' ||
    headerNorms[0] === 'acc' ||
    headerNorms[0] === 'noaccount';
  const hasWfmHeaders =
    headerSet.has('woid') ||
    headerSet.has('firstrespond') ||
    headerSet.has('firstresponse') ||
    headerSet.has('ttid') ||
    (startsWithAccount &&
      (headerSet.has('incomingchannel') || headerSet.has('detailmasalah')));

  if (hasWfmHeaders) {
    return 'HARIAN';
  }

  // 4. Fallback to sheet name keywords ("27 NTT", "27 WFM", "HIU", "INFOCOM")
  const upperName = sheetName.toUpperCase();
  if (/\bNTT\b/.test(upperName)) return 'NTT';
  if (/\b(WFM|HARIAN|CASE)\b/.test(upperName)) return 'HARIAN';
  if (/\bHIU\b/.test(upperName)) return 'HIU';
  if (/\bINFOCOM\b/.test(upperName)) return 'INFOCOM';

  return 'UNKNOWN';
}

/**
 * Inspects all sheets in a multi-sheet workbook for date extraction, emptiness, and Smart Routing.
 */
export function inspectWorkbookSheets(
  sheetNames: string[],
  sheetsData: Record<string, unknown[][]>,
  targetMonth: number,
  targetYear: number
): SheetInspection[] {
  return sheetNames.map((sheetName) => {
    const rawAoA = sheetsData[sheetName] ?? [];
    const nonEmptyRows = rawAoA
      .map((r) => (Array.isArray(r) ? r.map(cleanCellWhitespace) : []))
      .filter((r) => r.some((cell) => cell !== ''));

    const day = extractSheetDateDay(sheetName);
    const route = detectSheetRoute(sheetName, rawAoA);

    // Count valid data rows (excluding header and ghost rows lacking identifiers like ACC / NTT ID)
    let dataRowCount = nonEmptyRows.length;
    if (nonEmptyRows.length > 0 && route !== 'UNKNOWN') {
      const mapped = mapExcelRowsToSchema(route, rawAoA);
      dataRowCount = mapped.rows.length;
    }

    const isEmpty = dataRowCount === 0;
    let ignoredReason: string | undefined;
    if (isEmpty) {
      ignoredReason = 'Sheet kosong';
    } else if (day === null && /^sheet\s*\d*$/i.test(sheetName.trim())) {
      ignoredReason = 'Sheet standar tanpa tanggal';
    }

    const sheetDate =
      day !== null ? `${targetMonth}/${day}/${targetYear}` : null;

    return {
      sheetName,
      day,
      isEmpty,
      dataRowCount,
      route,
      sheetDate,
      ignoredReason,
    };
  });
}

/**
 * Returns sheet names matching the inclusive [fromDay, toDay] range (ignoring empty sheets).
 */
export function filterSheetsByDateRange(
  inspections: SheetInspection[],
  fromDay: number,
  toDay: number
): string[] {
  const minD = Math.min(fromDay, toDay);
  const maxD = Math.max(fromDay, toDay);

  return inspections
    .filter(
      (item) =>
        !item.isEmpty &&
        item.day !== null &&
        item.day >= minD &&
        item.day <= maxD
    )
    .map((item) => item.sheetName);
}

export interface SmartMapResult {
  rows: string[][];
  mappingNote: string;
}

/**
 * Smart Mapper for Excel / CSV AoA (Array of Arrays).
 * Cleans tabs/extra whitespace, swaps ACC/NTT ID & drops extra right columns on NTT,
 * and maps 9-column WorkLog WFM to Columns F..N on HARIAN.
 */
export function mapExcelRowsToSchema(
  tabKey: TabKey,
  rawAoA: unknown[][]
): SmartMapResult {
  const colCount = TAB_DEFINITIONS[tabKey].columns.length;
  const cleanedRows = rawAoA
    .map((r) => (Array.isArray(r) ? r.map(cleanCellWhitespace) : []))
    .filter((r) => r.some((cell) => cell !== ''));

  if (cleanedRows.length === 0) {
    return { rows: [], mappingNote: 'Tidak ada baris data yang ditemukan.' };
  }

  const aliases = getHeaderAliases(tabKey);
  const firstRow = cleanedRows[0];
  const normalizedFirst = firstRow.map(normalizeHeader);

  let headerHits = 0;
  for (const h of normalizedFirst) {
    if (h && h in aliases) headerHits++;
  }
  const hasHeader = headerHits >= 2;

  // Special Case 1: HARIAN WorkLog WFM 9-column layout (Account .. Remark/Outbond Note) -> F..N (5..13)
  if (tabKey === 'HARIAN') {
    const firstColIsAccount =
      hasHeader &&
      (normalizedFirst[0] === 'account' ||
        normalizedFirst[0] === 'acc' ||
        normalizedFirst[0] === 'noaccount');
    const isNineColWorkLogHeader =
      firstColIsAccount && firstRow.length >= 8 && firstRow.length <= 10;

    if (isNineColWorkLogHeader) {
      const dataRows = cleanedRows.slice(1);
      const mapped = dataRows
        .map((row) => {
          const out = new Array<string>(colCount).fill('');
          for (let srcIdx = 0; srcIdx < Math.min(row.length, 9); srcIdx++) {
            const aliasTarget = aliases[normalizedFirst[srcIdx]];
            const targetIdx =
              aliasTarget !== undefined && aliasTarget >= 5 && aliasTarget <= 13
                ? aliasTarget
                : 5 + srcIdx;
            out[targetIdx] = row[srcIdx] ?? '';
          }
          return out;
        })
        .filter((r) => hasRequiredRowIdentifier('HARIAN', r));
      return {
        rows: mapped,
        mappingNote:
          'Smart Mapper WorkLog WFM aktif: 9 kolom (Account s.d. Remark/Outbond Note) dipetakan otomatis ke Kolom F–N.',
      };
    }

    if (
      !hasHeader &&
      firstRow.length === 9 &&
      /^[0-9A-Za-z-]{5,}$/.test(firstRow[0]) &&
      !/^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(firstRow[0])
    ) {
      const mapped = cleanedRows
        .map((row) => {
          const out = new Array<string>(colCount).fill('');
          for (let i = 0; i < 9; i++) {
            out[5 + i] = row[i] ?? '';
          }
          return out;
        })
        .filter((r) => hasRequiredRowIdentifier('HARIAN', r));
      return {
        rows: mapped,
        mappingNote:
          'Smart Mapper WorkLog WFM (tanpa header): 9 kolom dipetakan otomatis ke Kolom F–N.',
      };
    }
  }

  // Special Case 2: NTT OUT & QUA Smart Mapper (ACC before NTT ID swap + ignore columns right of Remark/Outbond Note + drop rows missing ACC & NTT ID)
  if (tabKey === 'NTT' && hasHeader) {
    const accIdx = normalizedFirst.findIndex(
      (h) => h === 'acc' || h === 'account' || h === 'noacc' || h === 'custacc'
    );
    const nttIdx = normalizedFirst.findIndex(
      (h) => h === 'nttid' || h === 'ntt' || h === 'nontt' || h === 'idntt'
    );
    const remarkIdx = normalizedFirst.findIndex(
      (h) =>
        h === 'remarkoutbondnote' ||
        h === 'remarkoutboundnote' ||
        h === 'remark' ||
        h === 'outbondnote' ||
        h === 'outboundnote'
    );

    const swapped = accIdx !== -1 && nttIdx !== -1 && accIdx < nttIdx;
    const maxSrcCol = remarkIdx !== -1 ? remarkIdx : firstRow.length - 1;
    const ignoredCount =
      remarkIdx !== -1 ? Math.max(0, firstRow.length - 1 - remarkIdx) : 0;

    const dataRows = cleanedRows.slice(1);
    const rawMapped = dataRows.map((row) => {
      const out = new Array<string>(colCount).fill('');
      for (let srcIdx = 0; srcIdx <= maxSrcCol; srcIdx++) {
        const h = normalizedFirst[srcIdx];
        const targetIdx = aliases[h];
        if (targetIdx !== undefined) {
          out[targetIdx] = row[srcIdx] ?? '';
        }
      }
      return out;
    });

    const mapped = rawMapped.filter((r) => hasRequiredRowIdentifier('NTT', r));
    const droppedEmptyCount = rawMapped.length - mapped.length;

    const notes: string[] = ['Smart Mapper NTT aktif'];
    if (swapped) {
      notes.push('posisi ACC & NTT ID otomatis ditukar menjadi NTT ID lalu Account');
    }
    if (ignoredCount > 0) {
      notes.push(
        `${ignoredCount} kolom referensi di sebelah kanan Remark/Outbond Note diabaikan`
      );
    }
    if (droppedEmptyCount > 0) {
      notes.push(
        `${droppedEmptyCount} baris kosong tanpa ACC/NTT ID dibuang`
      );
    }
    return {
      rows: mapped,
      mappingNote: `${notes.join('; ')}.`,
    };
  }

  // General header-based mapping
  if (hasHeader) {
    const dataRows = cleanedRows.slice(1);
    const mapped = dataRows
      .map((row) => {
        const out = new Array<string>(colCount).fill('');
        for (let srcIdx = 0; srcIdx < row.length; srcIdx++) {
          const h = normalizedFirst[srcIdx];
          const targetIdx = aliases[h];
          if (targetIdx !== undefined && targetIdx < colCount) {
            out[targetIdx] = row[srcIdx] ?? '';
          }
        }
        return out;
      })
      .filter((r) => hasRequiredRowIdentifier(tabKey, r));
    return {
      rows: mapped,
      mappingNote: `Header Excel terdeteksi (${headerHits} kolom cocok) dan dipetakan ke skema ${TAB_DEFINITIONS[tabKey].shortLabel}.`,
    };
  }

  // Fallback positional mapping (no header)
  const mapped = cleanedRows.map((row) => normalizeRowLength(row, colCount));
  return {
    rows: mapped,
    mappingNote: `Data tanpa header dimuat secara posisional ke skema ${TAB_DEFINITIONS[tabKey].shortLabel}.`,
  };
}

/**
 * Parses pasted Notepad / tab-separated / pipe-separated / semicolon-separated text locally.
 */
export function parseDelimitedText(tabKey: TabKey, rawText: string): SmartMapResult {
  const lines = rawText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l.length > 0);

  if (lines.length === 0) {
    return { rows: [], mappingNote: 'Teks kosong.' };
  }

  const hasTabs = lines.some((l) => l.includes('\t'));
  const hasPipes = !hasTabs && lines.some((l) => l.includes('|'));
  const hasSemicolons = !hasTabs && !hasPipes && lines.some((l) => l.includes(';'));

  const aoa: string[][] = lines.map((line) => {
    if (hasTabs) return line.split('\t').map(cleanCellWhitespace);
    if (hasPipes) return line.split('|').map(cleanCellWhitespace);
    if (hasSemicolons) return line.split(';').map(cleanCellWhitespace);
    if (line.includes(',')) return line.split(',').map(cleanCellWhitespace);
    if (/\s{2,}/.test(line)) return line.split(/\s{2,}/).map(cleanCellWhitespace);
    return [cleanCellWhitespace(line)];
  });

  return mapExcelRowsToSchema(tabKey, aoa);
}

function buildFallbackDoneRemark(tabKey: TabKey, detail: string, inbound: string): string {
  const combined = `${detail} ${inbound}`.toLowerCase();
  if (tabKey === 'NTT') {
    if (combined.includes('refresh') || combined.includes('ont')) return 'Done refresh ONT';
    if (combined.includes('aktivasi') || combined.includes('activate')) return 'Done aktivasi';
    if (combined.includes('config') || combined.includes('vlan')) return 'Done reconfig';
    return 'Done update';
  }
  if (combined.includes('refresh') || combined.includes('ont') || combined.includes('reset')) {
    return 'Done refresh ONT';
  }
  if (combined.includes('aktivasi') || combined.includes('activate')) {
    return 'Done aktivasi';
  }
  if (combined.includes('update') || combined.includes('ubah') || combined.includes('ganti')) {
    return 'Done update';
  }
  if (mentionsNocEscalation(combined)) {
    return 'Done eskalasi ke NOC';
  }
  return 'Done';
}

export interface AutoFillResult {
  rows: string[][];
  aiFilled: boolean[][];
}

/**
 * Applies deterministic operational auto-fill rules for "Status Selesai" on empty cells.
 */
export function applyDeterministicAutoFill(
  tabKey: TabKey,
  inputRows: string[][],
  defaults: GlobalDefaults,
  autoFillEnabled: boolean,
  existingAiMask?: boolean[][]
): AutoFillResult {
  const colCount = TAB_DEFINITIONS[tabKey].columns.length;
  const defaultDate = defaults.date.trim() || formatTodayMDYYYY();
  const defaultTime = (defaults.time ?? '').trim() || formatCurrentTimeHHmm();
  const defaultUser = defaults.user.trim();

  const outRows: string[][] = [];
  const outMask: boolean[][] = [];

  for (let rIdx = 0; rIdx < inputRows.length; rIdx++) {
    const row = normalizeRowLength(inputRows[rIdx], colCount);
    const mask = new Array<boolean>(colCount).fill(false);
    const prevMask = existingAiMask?.[rIdx];
    if (prevMask) {
      for (let c = 0; c < Math.min(prevMask.length, colCount); c++) {
        mask[c] = Boolean(prevMask[c]);
      }
    }

    const fillIfEmpty = (colIdx: number, val: string) => {
      if (!row[colIdx] && val) {
        row[colIdx] = val;
        mask[colIdx] = true;
      }
    };

    if (autoFillEnabled) {
      if (tabKey === 'HARIAN') {
        fillIfEmpty(0, defaultDate); // Date
        fillIfEmpty(1, defaultTime); // Time
        fillIfEmpty(2, row[0] || defaultDate); // Input Date
        fillIfEmpty(3, defaultUser); // InputBy
        fillIfEmpty(6, 'WFM'); // Incoming Channel
        fillIfEmpty(9, '-'); // First Respond
        fillIfEmpty(10, 'Done'); // DefAction

        const contextText = `${row[7]} ${row[8]} ${row[13]}`;
        const nextDept = mentionsNocEscalation(contextText) ? 'NOC' : 'FCR';
        fillIfEmpty(11, nextDept); // Next_Dept

        fillIfEmpty(13, buildFallbackDoneRemark('HARIAN', row[7], row[8])); // Remark/Outbond Note

        const weekNum = calculateWeekNum(row[0]);
        fillIfEmpty(16, weekNum); // WeekNum
      } else if (tabKey === 'NTT') {
        fillIfEmpty(0, defaultDate); // Date
        fillIfEmpty(1, defaultUser); // InputBy
        fillIfEmpty(4, 'OFM'); // Incoming Channel
        fillIfEmpty(6, 'Ticket Verify'); // Inbound Note
        fillIfEmpty(7, 'Done'); // DefAction
        fillIfEmpty(8, 'FCR'); // Next_Dept
        fillIfEmpty(9, buildFallbackDoneRemark('NTT', row[5], row[6])); // Remark/Outbond Note
      } else if (tabKey === 'HIU') {
        fillIfEmpty(0, defaultDate); // Date
        fillIfEmpty(4, defaultUser); // User
      } else if (tabKey === 'INFOCOM') {
        fillIfEmpty(0, defaultDate); // Tanggal
        fillIfEmpty(4, defaultUser); // User
      }
    }

    outRows.push(row);
    outMask.push(mask);
  }

  return { rows: outRows, aiFilled: outMask };
}

function normalizeDuplicateKeyPart(val: string | undefined): string {
  return cleanCellWhitespace(val ?? '')
    .replace(/^'/, '')
    .toLowerCase();
}

/**
 * Identifies indices of duplicate rows (marks 2nd and subsequent occurrences)
 * using the exact Google Sheets composite unique keys:
 *  - NTT OUT & QUA (List Incoming TA 2026): InputBy (col 1) + Account (col 3)
 *  - List Case Manual / 2 (List Incoming TA 2026): InputBy (col 3) + Account (col 5)
 *  - Update HIU (Update HIU & Aktivasi Infocom): Acc (col 1) + User (col 4)
 *  - Aktivasi Infocom (Update HIU & Aktivasi Infocom): Acc LN (col 1) + User (col 4)
 *
 * Rows with the same Account/Acc but different InputBy/User are preserved.
 */
export function findDuplicateRowIndices(
  tabKey: TabKey,
  rows: string[][]
): Set<number> {
  const seen = new Set<string>();
  const duplicateIndices = new Set<number>();

  rows.forEach((row, index) => {
    let accountPart = '';
    let userPart = '';

    if (tabKey === 'HARIAN') {
      userPart = normalizeDuplicateKeyPart(row[3]); // InputBy
      accountPart = normalizeDuplicateKeyPart(row[5]); // Account
    } else if (tabKey === 'NTT') {
      userPart = normalizeDuplicateKeyPart(row[1]); // InputBy
      accountPart = normalizeDuplicateKeyPart(row[3]); // Account
    } else if (tabKey === 'HIU') {
      accountPart = normalizeDuplicateKeyPart(row[1]); // Acc
      userPart = normalizeDuplicateKeyPart(row[4]); // User
    } else {
      accountPart = normalizeDuplicateKeyPart(row[1]); // Acc LN
      userPart = normalizeDuplicateKeyPart(row[4]); // User
    }

    // Only check duplicates when Account / Acc / Acc LN is present
    if (!accountPart) return;

    const fingerprint = `${userPart}||${accountPart}`;
    if (seen.has(fingerprint)) {
      duplicateIndices.add(index);
    } else {
      seen.add(fingerprint);
    }
  });

  return duplicateIndices;
}

/**
 * Deduplicates rows and aligned aiFilled masks in a single batch, returning unique items + removed count.
 */
export function deduplicateBatch(
  tabKey: TabKey,
  rows: string[][],
  aiFilled: boolean[][],
  sourceSheets?: (string | undefined)[]
): {
  rows: string[][];
  aiFilled: boolean[][];
  sourceSheets: (string | undefined)[];
  removedCount: number;
} {
  const dupSet = findDuplicateRowIndices(tabKey, rows);
  const outRows: string[][] = [];
  const outMask: boolean[][] = [];
  const outSheets: (string | undefined)[] = [];

  for (let i = 0; i < rows.length; i++) {
    if (!dupSet.has(i)) {
      outRows.push(rows[i]);
      outMask.push(aiFilled[i]);
      outSheets.push(sourceSheets?.[i]);
    }
  }

  return {
    rows: outRows,
    aiFilled: outMask,
    sourceSheets: outSheets,
    removedCount: dupSet.size,
  };
}

export interface MultiSheetRouteOutput {
  byTab: Record<
    TabKey,
    {
      rows: string[][];
      aiFilled: boolean[][];
      sourceSheets: string[];
      duplicatesRemoved: number;
    }
  >;
  correctedDateCount: number;
  processedSheetsCount: number;
}

/**
 * Processes multiple checked Excel sheets at once:
 *  - Routes NTT sheets -> NTT tab, WFM sheets -> HARIAN tab, HIU -> HIU, INFOCOM -> INFOCOM
 *  - Fixes swapped day/month Excel dates using sheet day + targetMonth/targetYear
 *  - Applies Status Selesai auto-fill (including WeekNum from corrected date)
 *  - Auto-deduplicates local duplicates per target tab batch
 */
export function processSelectedWorkbookSheets(params: {
  selectedSheetNames: string[];
  inspections: SheetInspection[];
  sheetsData: Record<string, unknown[][]>;
  fallbackTab: TabKey;
  targetMonth: number;
  targetYear: number;
  defaultUser: string;
  defaultTime: string;
  autoFillEnabled: boolean;
  autoDedupLocal?: boolean;
}): MultiSheetRouteOutput {
  const {
    selectedSheetNames,
    inspections,
    sheetsData,
    fallbackTab,
    targetMonth,
    targetYear,
    defaultUser,
    defaultTime,
    autoFillEnabled,
    autoDedupLocal = true,
  } = params;

  const inspectionMap = new Map(inspections.map((i) => [i.sheetName, i]));
  const rawBuckets: Record<
    TabKey,
    { rows: string[][]; aiFilled: boolean[][]; sourceSheets: string[] }
  > = {
    NTT: { rows: [], aiFilled: [], sourceSheets: [] },
    HARIAN: { rows: [], aiFilled: [], sourceSheets: [] },
    HIU: { rows: [], aiFilled: [], sourceSheets: [] },
    INFOCOM: { rows: [], aiFilled: [], sourceSheets: [] },
  };

  let correctedDateCount = 0;
  let processedSheetsCount = 0;

  for (const sheetName of selectedSheetNames) {
    const info = inspectionMap.get(sheetName);
    if (!info || info.isEmpty) continue;

    const targetTab: TabKey =
      info.route === 'UNKNOWN' ? fallbackTab : info.route;
    const rawAoA = sheetsData[sheetName] ?? [];
    const mapped = mapExcelRowsToSchema(targetTab, rawAoA);
    if (mapped.rows.length === 0) continue;

    processedSheetsCount++;

    const sheetDefaultDate =
      info.sheetDate ?? buildDefaultDateForMonthYear(targetMonth, targetYear);

    const dateFixedRows: string[][] = [];
    const preAiMask: boolean[][] = [];

    for (const row of mapped.rows) {
      const nextRow = [...row];
      const mask = new Array<boolean>(nextRow.length).fill(false);

      // Column 0 is Date / Tanggal across all 4 operational tabs
      const { date: fixedDate, wasCorrected } = correctSwappedDate(
        nextRow[0],
        info.day,
        targetMonth,
        targetYear
      );
      if (fixedDate) {
        if (wasCorrected) {
          correctedDateCount++;
          mask[0] = true;
        } else if (!nextRow[0]) {
          mask[0] = true;
        }
        nextRow[0] = fixedDate;
      }

      // Also align Input Date (col 2) on HARIAN if empty or swapped
      if (targetTab === 'HARIAN') {
        if (!nextRow[2] && nextRow[0]) {
          nextRow[2] = nextRow[0];
          mask[2] = true;
        } else if (nextRow[2]) {
          const inputFix = correctSwappedDate(
            nextRow[2],
            info.day,
            targetMonth,
            targetYear
          );
          if (inputFix.wasCorrected) {
            correctedDateCount++;
            nextRow[2] = inputFix.date;
            mask[2] = true;
          }
        }
      }

      // Always populate default InputBy / User from filename or header input if empty
      const trimmedUser = defaultUser.trim();
      if (trimmedUser) {
        const userColIdx =
          targetTab === 'NTT' ? 1 : targetTab === 'HARIAN' ? 3 : 4;
        if (!nextRow[userColIdx]) {
          nextRow[userColIdx] = trimmedUser;
          mask[userColIdx] = true;
        }
      }

      dateFixedRows.push(nextRow);
      preAiMask.push(mask);
    }

    const filled = applyDeterministicAutoFill(
      targetTab,
      dateFixedRows,
      {
        user: defaultUser,
        date: sheetDefaultDate,
        time: defaultTime,
      },
      autoFillEnabled,
      preAiMask
    );

    const bucket = rawBuckets[targetTab];
    for (let i = 0; i < filled.rows.length; i++) {
      bucket.rows.push(filled.rows[i]);
      bucket.aiFilled.push(filled.aiFilled[i]);
      bucket.sourceSheets.push(sheetName);
    }
  }

  const byTab = {} as MultiSheetRouteOutput['byTab'];
  (['NTT', 'HARIAN', 'HIU', 'INFOCOM'] as TabKey[]).forEach((tab) => {
    const b = rawBuckets[tab];
    if (autoDedupLocal && b.rows.length > 0) {
      const deduped = deduplicateBatch(tab, b.rows, b.aiFilled, b.sourceSheets);
      byTab[tab] = {
        rows: deduped.rows,
        aiFilled: deduped.aiFilled,
        sourceSheets: deduped.sourceSheets.map((s) => s ?? ''),
        duplicatesRemoved: deduped.removedCount,
      };
    } else {
      byTab[tab] = {
        rows: b.rows,
        aiFilled: b.aiFilled,
        sourceSheets: b.sourceSheets,
        duplicatesRemoved: 0,
      };
    }
  });

  return {
    byTab,
    correctedDateCount,
    processedSheetsCount,
  };
}

export const NO_CORS_SUCCESS_MESSAGE =
  'Berhasil dikirim ke Google Sheets! Silakan cek baris paling bawah di tab tujuan.';

/**
 * Removes hidden/zero-width Unicode characters, control characters, Markdown link syntax
 * `[label](url)`, angle brackets/quotes, and trims whitespace before normalizing an
 * Apps Script Web App URL so it always ends cleanly with `/exec`.
 * Returns `''` if the input is empty or does not contain a valid `http(s)://` URL.
 */
export function normalizeAppsScriptUrl(rawUrl: string): string {
  // 1. Strip invisible / zero-width / BOM / bidi / control characters and normalize NBSP
  let cleaned = String(rawUrl ?? '')
    .replace(/[\u200B-\u200F\u202A-\u202E\u2060-\u206F\uFEFF\u00AD]/g, '')
    .replace(/[\u0000-\u001F\u007F]/g, ' ')
    .replace(/\u00A0/g, ' ')
    .trim();

  if (!cleaned) return '';

  // 2. Unwrap Markdown link syntax: [text](https://...) or [url](url "title")
  const mdLinkMatch = cleaned.match(
    /\[[^\]]*\]\(\s*<?(https?:\/\/[^\s)>"']+)>?(?:\s+["'][^"']*["'])?\s*\)/i
  );
  if (mdLinkMatch && mdLinkMatch[1]) {
    cleaned = mdLinkMatch[1].trim();
  }

  // 3. Strip wrapping angle brackets, quotes, or backticks
  cleaned = cleaned.replace(/^[<"'`]+|[>"'`]+$/g, '').trim();

  // 4. Extract the plain HTTP(S) URL if surrounding text/brackets/spaces exist
  const httpMatch = cleaned.match(/https?:\/\/[^\s"'<>)\]]+/i);
  if (httpMatch && httpMatch[0]) {
    cleaned = httpMatch[0];
  }

  // Remove any remaining internal whitespace
  cleaned = cleaned.replace(/\s+/g, '').trim();

  if (!/^https?:\/\/[^/]+/i.test(cleaned)) {
    return '';
  }

  // 5. Split query/hash so path normalization stays clean
  const splitIdx = cleaned.search(/[?#]/);
  let base = splitIdx === -1 ? cleaned : cleaned.slice(0, splitIdx);
  const suffix = splitIdx === -1 ? '' : cleaned.slice(splitIdx);

  // Strip trailing slashes
  base = base.replace(/\/+$/, '');

  // Replace trailing /dev with /exec (case-insensitive)
  if (/\/dev$/i.test(base)) {
    base = base.replace(/\/dev$/i, '/exec');
  } else if (/\/exec$/i.test(base)) {
    base = base.replace(/\/exec$/i, '/exec');
  } else if (/script\.google\.com\/macros\//i.test(base)) {
    base = `${base}/exec`;
  } else {
    base = `${base}/exec`;
  }

  return `${base}${suffix}`;
}

/**
 * Resolves the canonical Google Sheets target tab name for each operational tab key:
 *  - NTT     -> "NTT OUT & QUA"
 *  - HARIAN  -> requestedTabName (e.g. "List Case Manual 2" or "List Case Manual")
 *  - HIU     -> "Update HIU"
 *  - INFOCOM -> "Aktivasi Infocom"
 */
export function resolveTargetTabName(
  tabKey: TabKey,
  requestedTabName?: string
): string {
  if (tabKey === 'NTT') return 'NTT OUT & QUA';
  if (tabKey === 'HIU') return 'Update HIU';
  if (tabKey === 'INFOCOM') return 'Aktivasi Infocom';
  const trimmed = (requestedTabName ?? '').trim();
  return trimmed || TAB_DEFINITIONS.HARIAN.defaultTabName;
}

/**
 * Resolves the exact Google Apps Script Webhook URL for each operational tab:
 *  - HIU & INFOCOM -> Webhook URL 1 (GSheet Update HIU & Aktivasi Infocom)
 *  - NTT & HARIAN  -> Webhook URL 2 (GSheet List Incoming TA 2026 / Harian)
 */
export function resolveWebhookEndpoint(
  tabKey: TabKey,
  webhookUrl1: string,
  webhookUrl2: string
): { slot: WebhookSlot; url: string; label: string; wasNormalized: boolean } {
  const raw = tabKey === 'HIU' || tabKey === 'INFOCOM' ? webhookUrl1 : webhookUrl2;
  const normalized = normalizeAppsScriptUrl(raw);
  const wasNormalized = normalized.length > 0 && normalized !== raw;

  if (tabKey === 'HIU' || tabKey === 'INFOCOM') {
    return {
      slot: 'WEBHOOK_1',
      url: normalized,
      label: 'Webhook URL 1 (GSheet HIU & Aktivasi Infocom)',
      wasNormalized,
    };
  }
  return {
    slot: 'WEBHOOK_2',
    url: normalized,
    label: 'Webhook URL 2 (GSheet List Harian)',
    wasNormalized,
  };
}

export interface ParsedAppsScriptResponse {
  ok: boolean;
  sheet: string;
  inserted: number;
  startRow: number | null;
  skipped: number;
  message: string;
  rawResponse: string;
}

function toFiniteNumber(value: unknown): number | null {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (typeof value === 'string' && value.trim() !== '') {
    const parsed = Number(value.trim());
    if (Number.isFinite(parsed)) return parsed;
  }
  return null;
}

/**
 * Parses the raw response text from a Google Apps Script Webhook `doPost` endpoint.
 * Preserves actual `sheet`/`tabName`, `inserted`, `startRow`, `skipped`, and `message` fields
 * without swallowing Apps Script error messages or treating HTML error/login pages as success.
 */
export function parseAppsScriptResponse(params: {
  ok: boolean;
  status: number;
  responseText: string;
  fallbackTabName: string;
  sentRowCount: number;
}): ParsedAppsScriptResponse {
  const { ok, status, responseText, fallbackTabName, sentRowCount } = params;
  const trimmed = (responseText ?? '').trim();

  if (!trimmed) {
    if (!ok) {
      return {
        ok: false,
        sheet: fallbackTabName,
        inserted: 0,
        startRow: null,
        skipped: 0,
        message: `HTTP ${status} — Respons kosong dari Webhook Google Apps Script.`,
        rawResponse: '',
      };
    }
    return {
      ok: true,
      sheet: fallbackTabName,
      inserted: sentRowCount,
      startRow: null,
      skipped: 0,
      message: 'Terkirim ke Apps Script (respons kosong, HTTP 200).',
      rawResponse: '',
    };
  }

  let parsed: Record<string, unknown> | null = null;
  try {
    const candidate: unknown = JSON.parse(trimmed);
    if (candidate && typeof candidate === 'object' && !Array.isArray(candidate)) {
      parsed = candidate as Record<string, unknown>;
    }
  } catch {
    parsed = null;
  }

  if (!parsed) {
    const isHtml = /^</.test(trimmed) || /<html|<!doctype/i.test(trimmed);
    const snippet = trimmed.replace(/\s+/g, ' ').slice(0, 240);
    return {
      ok: false,
      sheet: fallbackTabName,
      inserted: 0,
      startRow: null,
      skipped: 0,
      message: isHtml
        ? `Respons Apps Script berupa HTML bukan JSON (HTTP ${status}). Pastikan URL Web App benar dan akses deployment disetel ke "Anyone".`
        : `Respons Apps Script bukan format JSON valid (HTTP ${status}): ${snippet}`,
      rawResponse: trimmed.slice(0, 600),
    };
  }

  const rawStatus =
    typeof parsed.status === 'string' ? parsed.status.trim().toLowerCase() : '';
  const hasExplicitError =
    rawStatus === 'error' ||
    rawStatus === 'failed' ||
    rawStatus === 'fail' ||
    parsed.success === false ||
    parsed.ok === false ||
    (typeof parsed.error === 'string' && parsed.error.trim().length > 0);

  const isSuccess = ok && !hasExplicitError;

  const sheetCandidates = [
    parsed.sheet,
    parsed.tabName,
    parsed.sheetName,
    parsed.tab,
  ];
  let sheet = fallbackTabName;
  for (const c of sheetCandidates) {
    if (typeof c === 'string' && c.trim()) {
      sheet = c.trim();
      break;
    }
  }

  const parsedInserted =
    toFiniteNumber(parsed.inserted) ??
    toFiniteNumber(parsed.insertedCount) ??
    toFiniteNumber(parsed.added) ??
    toFiniteNumber(parsed.count);
  const inserted = parsedInserted ?? (isSuccess ? sentRowCount : 0);

  const startRow =
    toFiniteNumber(parsed.startRow) ??
    toFiniteNumber(parsed.firstRow) ??
    toFiniteNumber(parsed.rowStart);

  const skipped =
    toFiniteNumber(parsed.skipped) ??
    toFiniteNumber(parsed.skippedCount) ??
    toFiniteNumber(parsed.duplicates) ??
    toFiniteNumber(parsed.duplicateCount) ??
    0;

  const rawMessage =
    (typeof parsed.message === 'string' && parsed.message.trim()) ||
    (typeof parsed.error === 'string' && parsed.error.trim()) ||
    '';

  const message = isSuccess
    ? rawMessage
    : rawMessage ||
      `Webhook Google Apps Script mengembalikan status gagal (HTTP ${status}).`;

  return {
    ok: isSuccess,
    sheet,
    inserted,
    startRow,
    skipped,
    message,
    rawResponse: trimmed.slice(0, 1000),
  };
}

/**
 * Formats the Google Apps Script Webhook response `{ inserted, skipped, sheet, startRow }` into a crisp Indonesian notification.
 */
export function formatWebhookResultMessage(params: {
  inserted: number;
  skipped?: number;
  sheet: string;
  startRow?: number | null;
}): string {
  const { inserted, skipped = 0, sheet, startRow = null } = params;
  const extras: string[] = [];
  if (startRow !== null && Number.isFinite(startRow)) {
    extras.push(`mulai baris #${startRow}`);
  }
  if (skipped > 0) {
    extras.push(`${skipped} baris duplikat dilewati`);
  }
  if (extras.length > 0) {
    return `Berhasil input ${inserted} baris baru ke ${sheet} (${extras.join(', ')})`;
  }
  return `Berhasil input ${inserted} baris baru ke ${sheet}`;
}

/**
 * Builds the exact JSON payload expected by the Google Apps Script Webhook:
 * { target, tabName, rows }
 * Applies leading-zero apostrophe escaping to protect Site ID, Account, etc.
 */
export function buildWebhookPayload(
  tabKey: TabKey,
  tabName: string,
  rows: string[][]
): WebhookPayload {
  const colCount = TAB_DEFINITIONS[tabKey].columns.length;
  const preparedRows = (Array.isArray(rows) ? rows : [])
    .map((row) => normalizeRowLength(Array.isArray(row) ? row : [], colCount))
    .filter((row) => {
      if (!row.some((cell) => cell.trim() !== '')) return false;
      // On NTT, strictly discard empty/ghost rows that lack both NTT ID and Account/ACC
      if (tabKey === 'NTT') {
        return hasRequiredRowIdentifier('NTT', row);
      }
      return true;
    })
    .map((row) => row.map((cell) => preserveLeadingZero(cell)));

  return {
    target: tabKey,
    tabName: resolveTargetTabName(tabKey, tabName),
    rows: preparedRows,
  };
}

export type PreparedWebhookDelivery =
  | {
      ok: true;
      endpoint: ReturnType<typeof resolveWebhookEndpoint>;
      payload: WebhookPayload;
      requestBody: string;
      rowCount: number;
    }
  | {
      ok: false;
      reason: 'NO_ROWS' | 'INVALID_URL';
      message: string;
      endpoint: ReturnType<typeof resolveWebhookEndpoint>;
      payload: WebhookPayload;
      rowCount: number;
    };

/**
 * Validates and prepares a webhook POST delivery synchronously from a snapshot
 * of the active table rows so 0-row payloads and malformed/Markdown URLs are
 * strictly blocked before `fetch` is ever called.
 */
export function prepareWebhookDelivery(params: {
  tabKey: TabKey;
  requestedTabName: string;
  tableRows: string[][];
  webhookUrl1: string;
  webhookUrl2: string;
  hasUnprocessedRawText?: boolean;
}): PreparedWebhookDelivery {
  const {
    tabKey,
    requestedTabName,
    tableRows,
    webhookUrl1,
    webhookUrl2,
    hasUnprocessedRawText = false,
  } = params;

  const endpoint = resolveWebhookEndpoint(tabKey, webhookUrl1, webhookUrl2);
  const resolvedTabName = resolveTargetTabName(tabKey, requestedTabName);
  const payload = buildWebhookPayload(tabKey, resolvedTabName, tableRows);

  if (payload.rows.length === 0) {
    const message = hasUnprocessedRawText
      ? 'Tidak ada baris yang siap dikirim di tabel preview. Klik "Muat Langsung (Tanpa AI)" atau "Proses & Lengkapi dengan AI" terlebih dahulu sebelum mengirim.'
      : tableRows.length > 0
      ? `Tidak ada baris valid yang siap dikirim ke ${resolvedTabName}. Pastikan kolom utama (seperti NTT ID / Account) sudah terisi dan bukan baris kosong.`
      : `Tidak ada baris yang siap dikirim ke ${resolvedTabName}. Unggah file Excel, tempel data Notepad lalu proses, atau tambahkan baris di tabel terlebih dahulu.`;

    return {
      ok: false,
      reason: 'NO_ROWS',
      message,
      endpoint,
      payload,
      rowCount: 0,
    };
  }

  if (!endpoint.url) {
    const slotLabel =
      endpoint.slot === 'WEBHOOK_1'
        ? 'Webhook URL 1 — GSheet Update HIU & Aktivasi Infocom'
        : 'Webhook URL 2 — GSheet List Incoming TA 2026';
    return {
      ok: false,
      reason: 'INVALID_URL',
      message: `URL Webhook tidak valid atau masih kosong. Masukkan URL Web App Apps Script (https://script.google.com/macros/s/.../exec) pada kolom "${slotLabel}" di panel pengaturan atas.`,
      endpoint,
      payload,
      rowCount: payload.rows.length,
    };
  }

  const requestBody = JSON.stringify({
    target: payload.target,
    tabName: payload.tabName,
    rows: payload.rows,
  });

  return {
    ok: true,
    endpoint,
    payload,
    requestBody,
    rowCount: payload.rows.length,
  };
}

