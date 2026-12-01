import { AlertCircle, CheckCircle2, RotateCcw, X } from 'lucide-react';
import { useCallback, useEffect, useMemo, useState } from 'react';
import { ConfigBar } from './components/ConfigBar';
import { InputWorkspace } from './components/InputWorkspace';
import { PreviewTable } from './components/PreviewTable';
import { Sidebar } from './components/Sidebar';
import {
  AiAutoFillResponse,
  DEFAULT_WEBHOOK_URL_1,
  DEFAULT_WEBHOOK_URL_2,
  DeliveryLogEntry,
  HarianTabName,
  INDONESIAN_MONTHS,
  PreviewRow,
  TAB_DEFINITIONS,
  TabKey,
} from './types/sheets';
import { ParsedWorkbook, parseExcelFile } from './utils/excelParser';
import { SAMPLE_RAW_TEXT } from './utils/sampleData';
import {
  applyDeterministicAutoFill,
  buildDefaultDateForMonthYear,
  buildWebhookPayload,
  deduplicateBatch,
  detectMonthYearFromFilename,
  detectUserFromFilename,
  filterSheetsByDateRange,
  formatCurrentTimeHHmm,
  formatWebhookResultMessage,
  inferTargetMonthYearFromWorkbook,
  inspectWorkbookSheets,
  normalizeAppsScriptUrl,
  parseDelimitedText,
  prepareWebhookDelivery,
  processSelectedWorkbookSheets,
  resolveTargetTabName,
  resolveWebhookEndpoint,
} from './utils/sheetLogic';

const STORAGE_WEBHOOK_1_KEY = 'sheetops_webhook_url_1_hiu_v4';
const STORAGE_WEBHOOK_2_KEY = 'sheetops_webhook_url_2_harian_v5';
const STORAGE_USER_KEY = 'sheetops_default_user_v1';
const STORAGE_AUTO_CLEAR_KEY = 'sheetops_auto_clear_after_send_v1';

interface TabWorkspaceState {
  rawText: string;
  lastProcessedRawText: string;
  mappingNote: string | null;
  rows: PreviewRow[];
}

function createInitialTabState(): TabWorkspaceState {
  return {
    rawText: '',
    lastProcessedRawText: '',
    mappingNote: null,
    rows: [],
  };
}

let rowIdCounter = 1;
function makePreviewRows(
  cellsMatrix: string[][],
  aiMaskMatrix?: boolean[][],
  sourceSheets?: string[]
): PreviewRow[] {
  return cellsMatrix.map((cells, idx) => ({
    id: `row_${Date.now()}_${rowIdCounter++}`,
    cells,
    aiFilled:
      aiMaskMatrix?.[idx] ?? new Array<boolean>(cells.length).fill(false),
    sourceSheet: sourceSheets?.[idx],
  }));
}

interface BannerNotice {
  type: 'success' | 'error' | 'info';
  title: string;
  detail?: string;
  showClearAction?: boolean;
}

export default function App() {
  const [activeTab, setActiveTab] = useState<TabKey>('NTT');

  // Persisted 2 separate Webhook URLs (always sanitized to plain /exec URLs on load)
  const [webhookUrl1, setWebhookUrl1] = useState<string>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_WEBHOOK_1_KEY);
      const cleaned = saved ? normalizeAppsScriptUrl(saved) : '';
      return cleaned || DEFAULT_WEBHOOK_URL_1;
    } catch {
      return DEFAULT_WEBHOOK_URL_1;
    }
  });

  const [webhookUrl2, setWebhookUrl2] = useState<string>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_WEBHOOK_2_KEY);
      const cleaned = saved ? normalizeAppsScriptUrl(saved) : '';
      return cleaned || DEFAULT_WEBHOOK_URL_2;
    } catch {
      return DEFAULT_WEBHOOK_URL_2;
    }
  });

  const [defaultUser, setDefaultUser] = useState<string>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_USER_KEY);
      return saved !== null && saved.trim() !== '' ? saved : 'aanri';
    } catch {
      return 'aanri';
    }
  });

  const [autoClearAfterSend, setAutoClearAfterSend] = useState<boolean>(() => {
    try {
      const saved = localStorage.getItem(STORAGE_AUTO_CLEAR_KEY);
      return saved === null ? true : saved === 'true';
    } catch {
      return true;
    }
  });

  const now = useMemo(() => new Date(), []);
  const [targetMonth, setTargetMonth] = useState<number>(
    () => now.getMonth() + 1
  );
  const [targetYear, setTargetYear] = useState<number>(() => now.getFullYear());
  const [autoFillEnabled, setAutoFillEnabled] = useState<boolean>(true);
  const [harianTabName, setHarianTabName] =
    useState<HarianTabName>('List Case Manual 2');
  const [detectedUserNotice, setDetectedUserNotice] = useState<string | null>(
    null
  );
  const [detectedMonthNotice, setDetectedMonthNotice] = useState<string | null>(
    null
  );

  // Shared multi-sheet Excel workbook state (routes automatically to NTT, HARIAN, HIU, INFOCOM)
  const [workbook, setWorkbook] = useState<ParsedWorkbook | null>(null);
  const [fromDay, setFromDay] = useState<number>(1);
  const [toDay, setToDay] = useState<number>(31);
  const [selectedSheetNames, setSelectedSheetNames] = useState<string[]>([]);

  // Per-tab operational state
  const [tabStates, setTabStates] = useState<Record<TabKey, TabWorkspaceState>>(
    () => ({
      NTT: createInitialTabState(),
      HARIAN: createInitialTabState(),
      HIU: createInitialTabState(),
      INFOCOM: createInitialTabState(),
    })
  );

  const [isProcessingAi, setIsProcessingAi] = useState(false);
  const [isSending, setIsSending] = useState(false);
  const [banner, setBanner] = useState<BannerNotice | null>(null);
  const [deliveryLogs, setDeliveryLogs] = useState<DeliveryLogEntry[]>([]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_WEBHOOK_1_KEY, webhookUrl1);
    } catch {
      // ignore storage errors
    }
  }, [webhookUrl1]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_WEBHOOK_2_KEY, webhookUrl2);
    } catch {
      // ignore storage errors
    }
  }, [webhookUrl2]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_USER_KEY, defaultUser);
    } catch {
      // ignore storage errors
    }
  }, [defaultUser]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_AUTO_CLEAR_KEY, String(autoClearAfterSend));
    } catch {
      // ignore storage errors
    }
  }, [autoClearAfterSend]);

  const currentTabState = tabStates[activeTab];
  const currentDef = TAB_DEFINITIONS[activeTab];
  const currentTargetTabName = resolveTargetTabName(
    activeTab,
    activeTab === 'HARIAN' ? harianTabName : currentDef.defaultTabName
  );

  const defaultDateString = useMemo(
    () => buildDefaultDateForMonthYear(targetMonth, targetYear),
    [targetMonth, targetYear]
  );

  const sheetInspections = useMemo(() => {
    if (!workbook) return [];
    return inspectWorkbookSheets(
      workbook.sheetNames,
      workbook.sheetsData,
      targetMonth,
      targetYear
    );
  }, [workbook, targetMonth, targetYear]);

  const updateCurrentTab = useCallback(
    (updater: (prev: TabWorkspaceState) => TabWorkspaceState) => {
      setTabStates((prev) => ({
        ...prev,
        [activeTab]: updater(prev[activeTab]),
      }));
    },
    [activeTab]
  );

  const rowCounts = useMemo<Record<TabKey, number>>(
    () => ({
      NTT: tabStates.NTT.rows.length,
      HARIAN: tabStates.HARIAN.rows.length,
      HIU: tabStates.HIU.rows.length,
      INFOCOM: tabStates.INFOCOM.rows.length,
    }),
    [tabStates]
  );

  const runSmartRouterImport = useCallback(
    (params: {
      wb: ParsedWorkbook;
      sheetsToImport: string[];
      month: number;
      year: number;
      user: string;
      autoFill: boolean;
      fallbackTab: TabKey;
    }) => {
      const inspections = inspectWorkbookSheets(
        params.wb.sheetNames,
        params.wb.sheetsData,
        params.month,
        params.year
      );

      const routed = processSelectedWorkbookSheets({
        selectedSheetNames: params.sheetsToImport,
        inspections,
        sheetsData: params.wb.sheetsData,
        fallbackTab: params.fallbackTab,
        targetMonth: params.month,
        targetYear: params.year,
        defaultUser: params.user,
        defaultTime: formatCurrentTimeHHmm(),
        autoFillEnabled: params.autoFill,
        autoDedupLocal: true,
      });

      const summaryParts: string[] = [];
      let totalDuplicatesRemoved = 0;

      (['NTT', 'HARIAN', 'HIU', 'INFOCOM'] as TabKey[]).forEach((tab) => {
        const bucket = routed.byTab[tab];
        if (bucket.rows.length > 0) {
          totalDuplicatesRemoved += bucket.duplicatesRemoved;
          summaryParts.push(
            `${TAB_DEFINITIONS[tab].shortLabel}: ${bucket.rows.length} baris`
          );
        }
      });

      setTabStates((prev) => {
        const next = { ...prev };
        (['NTT', 'HARIAN', 'HIU', 'INFOCOM'] as TabKey[]).forEach((tab) => {
          const bucket = routed.byTab[tab];
          if (bucket.rows.length > 0) {
            next[tab] = {
              ...prev[tab],
              mappingNote: `Smart Router memuat ${bucket.rows.length} baris unik dari ${new Set(bucket.sourceSheets).size} sheet Excel.${
                bucket.duplicatesRemoved > 0
                  ? ` (${bucket.duplicatesRemoved} duplikat lokal dihapus otomatis)`
                  : ''
              }`,
              rows: makePreviewRows(
                bucket.rows,
                bucket.aiFilled,
                bucket.sourceSheets
              ),
            };
          } else if (params.sheetsToImport.length > 0) {
            if (prev[tab].rows.some((r) => Boolean(r.sourceSheet))) {
              next[tab] = {
                ...prev[tab],
                mappingNote: null,
                rows: [],
              };
            }
          }
        });
        return next;
      });

      // Automatically switch to a populated tab if the active tab got 0 rows from the batch
      if (routed.byTab[params.fallbackTab].rows.length === 0) {
        const firstPopulated = (['NTT', 'HARIAN', 'HIU', 'INFOCOM'] as TabKey[]).find(
          (t) => routed.byTab[t].rows.length > 0
        );
        if (firstPopulated) {
          setActiveTab(firstPopulated);
        }
      }

      const detailNotes: string[] = [];
      if (summaryParts.length > 0) {
        detailNotes.push(summaryParts.join(' · '));
      }
      if (routed.correctedDateCount > 0) {
        detailNotes.push(
          `${routed.correctedDateCount} tanggal tertukar otomatis diperbaiki`
        );
      }
      if (totalDuplicatesRemoved > 0) {
        detailNotes.push(
          `${totalDuplicatesRemoved} baris duplikat lokal dihapus otomatis`
        );
      }

      setBanner({
        type: 'info',
        title: `Smart Router selesai memproses ${routed.processedSheetsCount} sheet dari "${params.wb.fileName}"`,
        detail:
          detailNotes.join(' · ') ||
          'Tidak ada baris data yang cocok pada sheet yang dipilih.',
      });
    },
    []
  );

  const handleFileUpload = async (file: File) => {
    setBanner(null);
    try {
      const detectedUser = detectUserFromFilename(file.name);
      const effectiveUser = detectedUser ?? defaultUser;
      if (detectedUser) {
        setDefaultUser(detectedUser);
        setDetectedUserNotice(`Otomatis: ${detectedUser}`);
      } else {
        setDetectedUserNotice(null);
      }

      const wb = await parseExcelFile(file);
      if (wb.sheetNames.length === 0) {
        setBanner({
          type: 'error',
          title: 'File Excel kosong',
          detail: 'Tidak ada sheet yang ditemukan di dalam file yang diunggah.',
        });
        return;
      }

      const { month: filenameMonth, year: filenameYear } =
        detectMonthYearFromFilename(file.name);
      const inferredFromSheets =
        filenameMonth === null || filenameYear === null
          ? inferTargetMonthYearFromWorkbook(wb.sheetNames, wb.sheetsData)
          : { month: null, year: null };

      const detectedMonth = filenameMonth ?? inferredFromSheets.month;
      const detectedYear = filenameYear ?? inferredFromSheets.year;
      const effectiveMonth = detectedMonth ?? targetMonth;
      const effectiveYear = detectedYear ?? targetYear;

      if (detectedMonth) {
        setTargetMonth(detectedMonth);
        const mLabel =
          INDONESIAN_MONTHS.find((m) => m.value === detectedMonth)?.label ??
          String(detectedMonth);
        setDetectedMonthNotice(
          filenameMonth ? `Dari file: ${mLabel}` : `Dari sheet: ${mLabel}`
        );
      } else {
        setDetectedMonthNotice(null);
      }
      if (detectedYear) {
        setTargetYear(detectedYear);
      }

      const inspections = inspectWorkbookSheets(
        wb.sheetNames,
        wb.sheetsData,
        effectiveMonth,
        effectiveYear
      );

      // Select all non-empty dated sheets in range 1..31 (plus non-dated non-empty sheets if workbook is single-sheet/non-dated)
      const datedInRange = filterSheetsByDateRange(inspections, 1, 31);
      const initialSelected =
        datedInRange.length > 0
          ? datedInRange
          : inspections.filter((s) => !s.isEmpty).map((s) => s.sheetName);

      setWorkbook(wb);
      setFromDay(1);
      setToDay(31);
      setSelectedSheetNames(initialSelected);

      if (initialSelected.length === 0) {
        setBanner({
          type: 'error',
          title: 'Semua sheet kosong',
          detail: `File "${file.name}" tidak memiliki baris data yang bisa diimpor.`,
        });
        return;
      }

      runSmartRouterImport({
        wb,
        sheetsToImport: initialSelected,
        month: effectiveMonth,
        year: effectiveYear,
        user: effectiveUser,
        autoFill: autoFillEnabled,
        fallbackTab: activeTab,
      });
    } catch (err: unknown) {
      setBanner({
        type: 'error',
        title: 'Gagal membaca file Excel / CSV',
        detail:
          err instanceof Error
            ? err.message
            : 'Pastikan format file valid (.xlsx, .xls, atau .csv).',
      });
    }
  };

  const handleDateRangeChange = (nextFrom: number, nextTo: number) => {
    setFromDay(nextFrom);
    setToDay(nextTo);
    if (!workbook) return;

    const matching = filterSheetsByDateRange(sheetInspections, nextFrom, nextTo);
    setSelectedSheetNames(matching);
  };

  const handleToggleSheetSelection = (sheetName: string) => {
    setSelectedSheetNames((prev) =>
      prev.includes(sheetName)
        ? prev.filter((s) => s !== sheetName)
        : [...prev, sheetName]
    );
  };

  const handleSelectAllValidSheets = () => {
    setFromDay(1);
    setToDay(31);
    const allValid = sheetInspections
      .filter((s) => !s.isEmpty)
      .map((s) => s.sheetName);
    setSelectedSheetNames(allValid);
  };

  const handleImportSelectedSheets = () => {
    if (!workbook || selectedSheetNames.length === 0) return;
    runSmartRouterImport({
      wb: workbook,
      sheetsToImport: selectedSheetNames,
      month: targetMonth,
      year: targetYear,
      user: defaultUser,
      autoFill: autoFillEnabled,
      fallbackTab: activeTab,
    });
  };

  const handleClearWorkbook = () => {
    setWorkbook(null);
    setSelectedSheetNames([]);
    setFromDay(1);
    setToDay(31);
    setDetectedUserNotice(null);
    setDetectedMonthNotice(null);
  };

  const handleLoadDirectToTable = () => {
    setBanner(null);
    const trimmed = currentTabState.rawText.trim();
    if (!trimmed) return;

    const parsed = parseDelimitedText(activeTab, trimmed);
    const autoFilled = applyDeterministicAutoFill(
      activeTab,
      parsed.rows,
      {
        user: defaultUser,
        date: defaultDateString,
        time: formatCurrentTimeHHmm(),
      },
      autoFillEnabled
    );

    const deduped = deduplicateBatch(
      activeTab,
      autoFilled.rows,
      autoFilled.aiFilled
    );

    updateCurrentTab((prev) => ({
      ...prev,
      lastProcessedRawText: trimmed,
      mappingNote:
        deduped.removedCount > 0
          ? `${parsed.mappingNote} (${deduped.removedCount} duplikat lokal dihapus otomatis)`
          : parsed.mappingNote,
      rows: makePreviewRows(deduped.rows, deduped.aiFilled),
    }));
  };

  const handleProcessWithAi = async () => {
    setBanner(null);
    const trimmedRaw = currentTabState.rawText.trim();
    const existingMatrix = currentTabState.rows.map((r) => r.cells);
    const existingSources = currentTabState.rows.map((r) => r.sourceSheet ?? '');

    const rawTextToSend =
      trimmedRaw && trimmedRaw !== currentTabState.lastProcessedRawText
        ? trimmedRaw
        : '';

    const existingToSend =
      rawTextToSend && !workbook ? [] : existingMatrix;

    if (!rawTextToSend && existingToSend.length === 0) {
      setBanner({
        type: 'error',
        title: 'Data input masih kosong',
        detail:
          'Tempel teks Notepad/WA atau unggah file Excel terlebih dahulu sebelum memproses dengan AI.',
      });
      return;
    }

    setIsProcessingAi(true);
    try {
      const response = await fetch('/api/ai-autofill', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          tabKey: activeTab,
          rawText: rawTextToSend,
          existingRows: existingToSend,
          defaults: {
            user: defaultUser.trim(),
            date: defaultDateString,
            time: formatCurrentTimeHHmm(),
          },
          autoFillEnabled,
        }),
      });

      const data = (await response.json()) as Partial<AiAutoFillResponse> & {
        error?: string;
      };

      if (!response.ok) {
        throw new Error(
          data.error || `Gagal memanggil AI Auto-Fill (HTTP ${response.status}).`
        );
      }

      const resultRows = Array.isArray(data.rows) ? data.rows : [];
      const resultMask = Array.isArray(data.aiFilled) ? data.aiFilled : [];

      const deduped = deduplicateBatch(
        activeTab,
        resultRows,
        resultMask,
        existingSources
      );

      updateCurrentTab((prev) => ({
        ...prev,
        lastProcessedRawText: trimmedRaw,
        rows: makePreviewRows(
          deduped.rows,
          deduped.aiFilled,
          deduped.sourceSheets.map((s) => s ?? '')
        ),
      }));

      setBanner({
        type: 'success',
        title: `AI Auto-Fill selesai (${deduped.rows.length} baris unik)`,
        detail:
          (data.summary ||
            'Sel kosong telah dilengkapi sesuai aturan status selesai.') +
          (deduped.removedCount > 0
            ? ` (${deduped.removedCount} baris duplikat lokal otomatis dihapus)`
            : ''),
      });
    } catch (err: unknown) {
      setBanner({
        type: 'error',
        title: 'AI Auto-Fill gagal diproses',
        detail:
          err instanceof Error
            ? err.message
            : 'Terjadi kesalahan saat menghubungi layanan Gemini API.',
      });
    } finally {
      setIsProcessingAi(false);
    }
  };

  const handleCellChange = (rowId: string, colIdx: number, value: string) => {
    updateCurrentTab((prev) => ({
      ...prev,
      rows: prev.rows.map((r) => {
        if (r.id !== rowId) return r;
        const nextCells = [...r.cells];
        const nextAi = [...r.aiFilled];
        nextCells[colIdx] = value;
        nextAi[colIdx] = false;
        return { ...r, cells: nextCells, aiFilled: nextAi };
      }),
    }));
  };

  const handleDeleteRow = (rowId: string) => {
    updateCurrentTab((prev) => ({
      ...prev,
      rows: prev.rows.filter((r) => r.id !== rowId),
    }));
  };

  const handleAddEmptyRow = () => {
    const colCount = currentDef.columns.length;
    const emptyRow = new Array<string>(colCount).fill('');
    const filled = applyDeterministicAutoFill(
      activeTab,
      [emptyRow],
      {
        user: defaultUser,
        date: defaultDateString,
        time: formatCurrentTimeHHmm(),
      },
      autoFillEnabled
    );
    updateCurrentTab((prev) => ({
      ...prev,
      rows: [...prev.rows, ...makePreviewRows(filled.rows, filled.aiFilled)],
    }));
  };

  const handleRemoveDuplicates = (duplicateIds: Set<string>) => {
    updateCurrentTab((prev) => ({
      ...prev,
      rows: prev.rows.filter((r) => !duplicateIds.has(r.id)),
    }));
    setBanner({
      type: 'info',
      title: `${duplicateIds.size} baris duplikat dihapus`,
      detail: 'Hanya baris unik yang tersisa di tabel preview.',
    });
  };

  const handleClearData = useCallback(
    (options?: { keepBanner?: boolean }) => {
      updateCurrentTab(() => createInitialTabState());
      setWorkbook(null);
      setSelectedSheetNames([]);
      setFromDay(1);
      setToDay(31);
      setDetectedUserNotice(null);
      setDetectedMonthNotice(null);
      if (!options?.keepBanner) {
        setBanner(null);
      }
    },
    [updateCurrentTab]
  );

  const handleLoadSample = () => {
    setBanner(null);
    updateCurrentTab((prev) => ({
      ...prev,
      rawText: SAMPLE_RAW_TEXT[activeTab],
      lastProcessedRawText: '',
    }));
  };

  const appendDeliveryLog = useCallback((entry: DeliveryLogEntry) => {
    setDeliveryLogs((prev) => [entry, ...prev].slice(0, 10));
  }, []);

  const handleSendToSheets = async () => {
    if (isSending) return;
    setBanner(null);

    const nowTime = new Date().toLocaleTimeString('id-ID', {
      hour12: false,
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit',
    });

    // 1. Capture an immutable snapshot directly from the currently displayed/processed table rows
    const tableRowsSnapshot = currentTabState.rows.map((r) => [...r.cells]);
    const hasUnprocessedRawText =
      currentTabState.rawText.trim().length > 0 &&
      currentTabState.rows.length === 0;

    // 2. Validate rows (> 0), sanitize URL (strip Markdown/hidden chars), and build exact JSON payload
    const prepared = prepareWebhookDelivery({
      tabKey: activeTab,
      requestedTabName: currentTargetTabName,
      tableRows: tableRowsSnapshot,
      webhookUrl1,
      webhookUrl2,
      hasUnprocessedRawText,
    });

    if (!prepared.ok) {
      const title =
        prepared.reason === 'NO_ROWS'
          ? 'Tidak ada baris yang siap dikirim'
          : `${prepared.endpoint.label} tidak valid atau belum diisi`;

      setBanner({
        type: 'error',
        title,
        detail: prepared.message,
      });

      appendDeliveryLog({
        id: `log_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        timestamp: nowTime,
        target: prepared.payload.target,
        requestedTabName: prepared.payload.tabName,
        sheetName: prepared.payload.tabName,
        webhookSlot: prepared.endpoint.slot,
        webhookLabel: prepared.endpoint.label,
        webhookUrl: prepared.endpoint.url,
        status: 'error',
        httpStatus: null,
        sentRowCount: 0,
        inserted: 0,
        startRow: null,
        skipped: 0,
        message: prepared.message,
        rawResponse: '',
      });
      return;
    }

    const { endpoint, payload, rowCount: sentRowCount } = prepared;

    // Persist cleaned plain URL back to state (never touches table rows)
    if (endpoint.wasNormalized) {
      if (endpoint.slot === 'WEBHOOK_1') {
        setWebhookUrl1(endpoint.url);
      } else {
        setWebhookUrl2(endpoint.url);
      }
    }

    // 3. Execute server-side proxy POST FIRST while keeping table data intact on screen
    setIsSending(true);
    try {
      const response = await fetch('/api/webhook-proxy', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          url: endpoint.url,
          target: payload.target,
          tabName: payload.tabName,
          rows: payload.rows,
        }),
      });

      const result = (await response.json()) as {
        ok?: boolean;
        authRequired?: boolean;
        httpStatus?: number;
        url?: string;
        sheet?: string;
        inserted?: number;
        startRow?: number | null;
        skipped?: number;
        datesProcessed?: number | null;
        message?: string;
        rawResponse?: string;
      };

      const resolvedSheet = result.sheet || payload.tabName;
      const insertedCount =
        typeof result.inserted === 'number' ? result.inserted : 0;
      const skippedCount =
        typeof result.skipped === 'number' ? result.skipped : 0;
      const startRowVal =
        typeof result.startRow === 'number' ? result.startRow : null;
      const httpStatusVal =
        typeof result.httpStatus === 'number'
          ? result.httpStatus
          : response.status;
      const rawRespStr =
        typeof result.rawResponse === 'string' ? result.rawResponse : '';

      if (!response.ok || !result.ok) {
        const failMsg =
          result.message ||
          `Webhook Google Apps Script gagal merespons (HTTP ${httpStatusVal}).`;

        appendDeliveryLog({
          id: `log_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
          timestamp: nowTime,
          target: payload.target,
          requestedTabName: payload.tabName,
          sheetName: resolvedSheet,
          webhookSlot: endpoint.slot,
          webhookLabel: endpoint.label,
          webhookUrl: endpoint.url,
          status: 'error',
          httpStatus: httpStatusVal,
          sentRowCount,
          inserted: 0,
          startRow: null,
          skipped: skippedCount,
          message: failMsg,
          rawResponse: rawRespStr,
        });

        setBanner({
          type: 'error',
          title: result.authRequired
            ? 'Webhook Apps Script meminta Login Google (akses belum "Siapa saja / Anyone")'
            : 'Gagal mengirim data ke Google Sheets',
          detail: failMsg,
        });
        return;
      }

      const formattedSuccess =
        insertedCount === 0 && skippedCount > 0
          ? `0 baris baru ditambahkan ke ${resolvedSheet} (${skippedCount} baris dilewati oleh Apps Script)`
          : formatWebhookResultMessage({
              inserted: insertedCount,
              skipped: skippedCount,
              sheet: resolvedSheet,
              startRow: startRowVal,
            });

      const appsScriptMsg = result.message || formattedSuccess;

      // 4. Record exact real Apps Script response AFTER fetch completes
      appendDeliveryLog({
        id: `log_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        timestamp: nowTime,
        target: payload.target,
        requestedTabName: payload.tabName,
        sheetName: resolvedSheet,
        webhookSlot: endpoint.slot,
        webhookLabel: endpoint.label,
        webhookUrl: endpoint.url,
        status: 'success',
        httpStatus: httpStatusVal,
        sentRowCount,
        inserted: insertedCount,
        startRow: startRowVal,
        skipped: skippedCount,
        message: appsScriptMsg,
        rawResponse: rawRespStr,
      });

      // 5. Clear screen data ONLY AFTER confirmed insert (and never before fetch finishes)
      const didAutoClear = autoClearAfterSend && insertedCount > 0;
      if (didAutoClear) {
        handleClearData({ keepBanner: true });
      }

      setBanner({
        type: insertedCount > 0 ? 'success' : 'info',
        title: formattedSuccess,
        detail: `${
          result.message && result.message !== formattedSuccess
            ? `${result.message} · `
            : ''
        }Dikirim: ${sentRowCount} baris · Masuk: ${insertedCount} baris${
          skippedCount > 0 ? ` · Dilewati: ${skippedCount} baris` : ''
        }${
          didAutoClear
            ? ' · Data input & tabel preview otomatis dikosongkan.'
            : ''
        }`,
        showClearAction: true,
      });
    } catch (err: unknown) {
      const errMessage =
        err instanceof Error
          ? err.message
          : 'Terjadi kesalahan jaringan saat menghubungi server proxy Webhook.';

      appendDeliveryLog({
        id: `log_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
        timestamp: nowTime,
        target: payload.target,
        requestedTabName: payload.tabName,
        sheetName: payload.tabName,
        webhookSlot: endpoint.slot,
        webhookLabel: endpoint.label,
        webhookUrl: endpoint.url,
        status: 'error',
        httpStatus: null,
        sentRowCount,
        inserted: 0,
        startRow: null,
        skipped: 0,
        message: errMessage,
        rawResponse: err instanceof Error ? err.message : String(err),
      });

      setBanner({
        type: 'error',
        title: 'Gagal mengirim data ke Google Sheets',
        detail: errMessage,
      });
    } finally {
      setIsSending(false);
    }
  };

  const hasInputOrRows =
    currentTabState.rawText.trim().length > 0 ||
    currentTabState.rows.length > 0;

  const canClearData =
    hasInputOrRows || workbook !== null || selectedSheetNames.length > 0;

  const activeEndpoint = useMemo(
    () => resolveWebhookEndpoint(activeTab, webhookUrl1, webhookUrl2),
    [activeTab, webhookUrl1, webhookUrl2]
  );

  const validRowCount = useMemo(
    () =>
      buildWebhookPayload(
        activeTab,
        currentTargetTabName,
        currentTabState.rows.map((r) => r.cells)
      ).rows.length,
    [activeTab, currentTargetTabName, currentTabState.rows]
  );

  return (
    <div className="min-h-screen flex flex-col lg:flex-row bg-slate-50 text-slate-900">
      {/* Sidebar Navigation */}
      <Sidebar
        activeTab={activeTab}
        onSelectTab={(tab) => {
          setActiveTab(tab);
          setBanner(null);
        }}
        rowCounts={rowCounts}
      />

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Clean Contextual Top Header */}
        <header className="h-14 bg-white border-b border-slate-200 px-4 sm:px-6 flex items-center justify-between gap-4 shrink-0">
          <div className="flex items-center gap-2 min-w-0 text-sm">
            <span className="text-slate-500 hidden sm:inline whitespace-nowrap">
              Bulk Input Operasional
            </span>
            <span className="text-slate-300 hidden sm:inline" aria-hidden="true">
              /
            </span>
            <h1 className="font-semibold text-slate-900 truncate">
              {currentDef.label}
            </h1>
          </div>

          <div className="flex items-center gap-3 text-xs text-slate-500 shrink-0 whitespace-nowrap">
            <span>
              Payload:{' '}
              <span className="font-mono font-semibold text-slate-800">
                {activeTab}
              </span>
            </span>
          </div>
        </header>

        {/* Global Operational Config & 2-Webhook Settings Panel */}
        <ConfigBar
          activeTab={activeTab}
          webhookUrl1={webhookUrl1}
          onWebhookUrl1Change={setWebhookUrl1}
          webhookUrl2={webhookUrl2}
          onWebhookUrl2Change={setWebhookUrl2}
          defaultUser={defaultUser}
          onDefaultUserChange={(val) => {
            setDefaultUser(val);
            setDetectedUserNotice(null);
          }}
          targetMonth={targetMonth}
          onTargetMonthChange={(m) => {
            setTargetMonth(m);
            setDetectedMonthNotice(null);
          }}
          targetYear={targetYear}
          onTargetYearChange={setTargetYear}
          autoFillEnabled={autoFillEnabled}
          onAutoFillEnabledChange={setAutoFillEnabled}
          harianTabName={harianTabName}
          onHarianTabNameChange={setHarianTabName}
          detectedUserNotice={detectedUserNotice}
          detectedMonthNotice={detectedMonthNotice}
        />

        {/* Workspace Main Viewport */}
        <main className="flex-1 p-4 sm:p-6 space-y-5 max-w-[1600px] w-full mx-auto">
          {/* Status Notification Banner */}
          {banner && (
            <div
              role="status"
              aria-live="polite"
              className={`px-4 py-3 rounded-lg border flex flex-wrap sm:flex-nowrap items-start justify-between gap-3 text-xs sm:text-sm ${
                banner.type === 'success'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-950'
                  : banner.type === 'error'
                  ? 'bg-red-50 border-red-200 text-red-950'
                  : 'bg-sky-50 border-sky-200 text-sky-950'
              }`}
            >
              <div className="flex items-start gap-2.5 min-w-0">
                {banner.type === 'success' ? (
                  <CheckCircle2
                    className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5"
                    aria-hidden="true"
                  />
                ) : (
                  <AlertCircle
                    className={`w-4 h-4 shrink-0 mt-0.5 ${
                      banner.type === 'error' ? 'text-red-600' : 'text-sky-600'
                    }`}
                    aria-hidden="true"
                  />
                )}
                <div className="min-w-0">
                  <p className="font-semibold">{banner.title}</p>
                  {banner.detail && (
                    <p className="text-xs opacity-90 mt-0.5 leading-relaxed">
                      {banner.detail}
                    </p>
                  )}
                </div>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {banner.type === 'success' && banner.showClearAction && (
                  <button
                    type="button"
                    onClick={() => {
                      handleClearData({ keepBanner: false });
                      document.getElementById('notepad-paste-input')?.focus();
                    }}
                    className="h-7 px-2.5 inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-900 bg-white hover:bg-emerald-100/80 border border-emerald-300 rounded-md transition-colors whitespace-nowrap"
                  >
                    <RotateCcw className="w-3 h-3" aria-hidden="true" />
                    Input Data Baru (Clear)
                  </button>
                )}
                <button
                  type="button"
                  onClick={() => setBanner(null)}
                  aria-label="Tutup notifikasi"
                  className="p-1 rounded hover:bg-black/5 shrink-0"
                >
                  <X className="w-3.5 h-3.5" aria-hidden="true" />
                </button>
              </div>
            </div>
          )}

          {/* Dual Input Workspace (Notepad/WA + Multi-Sheet Excel with Date Range Filter & Smart Router) */}
          <InputWorkspace
            activeTab={activeTab}
            rawText={currentTabState.rawText}
            onRawTextChange={(val) =>
              updateCurrentTab((prev) => ({ ...prev, rawText: val }))
            }
            onLoadSample={handleLoadSample}
            workbook={workbook}
            sheetInspections={sheetInspections}
            selectedSheetNames={selectedSheetNames}
            fromDay={fromDay}
            toDay={toDay}
            onDateRangeChange={handleDateRangeChange}
            onToggleSheetSelection={handleToggleSheetSelection}
            onSelectAllValidSheets={handleSelectAllValidSheets}
            onImportSelectedSheets={handleImportSelectedSheets}
            onFileUpload={handleFileUpload}
            onClearWorkbook={handleClearWorkbook}
            mappingNote={currentTabState.mappingNote}
            isProcessingAi={isProcessingAi}
            onProcessWithAi={handleProcessWithAi}
            onLoadDirectToTable={handleLoadDirectToTable}
            onClearData={() => handleClearData()}
            hasInputOrRows={hasInputOrRows}
            canClearData={canClearData}
          />

          {/* Interactive Preview Table */}
          <PreviewTable
            activeTab={activeTab}
            targetTabName={currentTargetTabName}
            activeWebhookUrl={activeEndpoint.url}
            validRowCount={validRowCount}
            rows={currentTabState.rows}
            isProcessingAi={isProcessingAi}
            isSending={isSending}
            onCellChange={handleCellChange}
            onDeleteRow={handleDeleteRow}
            onAddEmptyRow={handleAddEmptyRow}
            onRemoveDuplicates={handleRemoveDuplicates}
            onClearData={() => handleClearData()}
            canClearData={canClearData}
            autoClearAfterSend={autoClearAfterSend}
            onAutoClearAfterSendChange={setAutoClearAfterSend}
            deliveryLogs={deliveryLogs}
            onClearDeliveryLogs={() => setDeliveryLogs([])}
            onSendToSheets={handleSendToSheets}
            onLoadSampleAndFill={handleLoadSample}
          />
        </main>
      </div>
    </div>
  );
}
