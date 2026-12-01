import test from 'node:test';
import assert from 'node:assert/strict';
import {
  applyDeterministicAutoFill,
  buildWebhookPayload,
  calculateWeekNum,
  cleanCellWhitespace,
  cleanHeaderName,
  correctSwappedDate,
  detectMonthYearFromFilename,
  detectSheetRoute,
  detectUserFromFilename,
  extractSheetDateDay,
  filterSheetsByDateRange,
  findDuplicateRowIndices,
  formatWebhookResultMessage,
  inferTargetMonthYearFromWorkbook,
  inspectWorkbookSheets,
  mapExcelRowsToSchema,
  mentionsNocEscalation,
  normalizeAppsScriptUrl,
  normalizeHeader,
  parseAppsScriptResponse,
  prepareWebhookDelivery,
  preserveLeadingZero,
  processSelectedWorkbookSheets,
  resolveTargetTabName,
  resolveWebhookEndpoint,
} from './sheetLogic';

test('detectUserFromFilename and detectMonthYearFromFilename parse WorkLog filenames', () => {
  assert.equal(
    detectUserFromFilename('WorkLog aanri November 2026.xlsx'),
    'aanri'
  );
  assert.equal(detectUserFromFilename('WorkLog npamungkas.xlsx'), 'npamungkas');
  assert.equal(detectUserFromFilename('Laporan_Harian.xlsx'), null);

  assert.deepEqual(
    detectMonthYearFromFilename('WorkLog aanri November 2026.xlsx'),
    { month: 11, year: 2026 }
  );
  assert.deepEqual(detectMonthYearFromFilename('WorkLog_budi_Agustus.xlsx'), {
    month: 8,
    year: null,
  });
});

test('extractSheetDateDay extracts 1-31 and ignores generic Sheet3 names', () => {
  assert.equal(extractSheetDateDay('03'), 3);
  assert.equal(extractSheetDateDay('24'), 24);
  assert.equal(extractSheetDateDay('27 NTT'), 27);
  assert.equal(extractSheetDateDay('27 WFM'), 27);
  assert.equal(extractSheetDateDay('29 WFM'), 29);
  assert.equal(extractSheetDateDay('Sheet3'), null);
  assert.equal(extractSheetDateDay('Sheet 1'), null);
});

test('correctSwappedDate fixes swapped day/month values using sheet day + target month/year', () => {
  const fixedIso = correctSwappedDate('2026-03-11', 3, 11, 2026);
  assert.deepEqual(fixedIso, { date: '11/3/2026', wasCorrected: true });

  const fixedSlash = correctSwappedDate('3/11/2026', 3, 11, 2026);
  assert.deepEqual(fixedSlash, { date: '11/3/2026', wasCorrected: true });

  const alreadyGood = correctSwappedDate('11/3/2026', 3, 11, 2026);
  assert.deepEqual(alreadyGood, { date: '11/3/2026', wasCorrected: false });

  const emptyCell = correctSwappedDate('', 27, 11, 2026);
  assert.deepEqual(emptyCell, { date: '11/27/2026', wasCorrected: false });
});

test('preserveLeadingZero and cleanCellWhitespace handle leading zeros and tabs', () => {
  assert.equal(preserveLeadingZero('0012345'), "'0012345");
  assert.equal(preserveLeadingZero("'0012345"), "'0012345");
  assert.equal(preserveLeadingZero('08:30'), '08:30');
  assert.equal(preserveLeadingZero('12345'), '12345');
  assert.equal(cleanCellWhitespace('  NTT-991\t  Acc\t 001  '), 'NTT-991 Acc 001');
});

test('calculateWeekNum computes week number from M/D/YYYY and ISO dates', () => {
  assert.equal(calculateWeekNum('1/1/2026'), '1');
  assert.equal(calculateWeekNum('11/27/2026'), '48');
  assert.equal(calculateWeekNum('11/30/2026'), '49');
});

test('Multi-sheet inspection, date range filtering (24-29), and Smart Router work end-to-end', () => {
  const sheetsData: Record<string, unknown[][]> = {
    '03': [
      [
        'Date',
        'InputBy',
        'ACC',
        'NTT ID',
        'Incoming Channel',
        'Detail Masalah',
        'Inbound Note',
        'DefAction',
        'Next_Dept',
        'Remark/Outbond Note',
        'RefExtra',
      ],
      [
        '2026-03-11',
        '',
        '00112233\t',
        'NTT-0301',
        '',
        'Cek\tredaman',
        '',
        '',
        '',
        '',
        'DROP_ME',
      ],
    ],
    '24': [
      ['Date', 'InputBy', 'ACC', 'NTT ID', 'Detail Masalah', 'Remark/Outbond Note'],
      ['11/24/2026', '', '00240001', 'NTT-2401', 'Verifikasi tiket', ''],
    ],
    '27 NTT': [
      ['Date', 'InputBy', 'ACC', 'NTT ID', 'Detail Masalah', 'Remark/Outbond Note'],
      ['', '', '00270001', 'NTT-2701', 'Ticket outage', ''],
      ['', '', '00270001', 'NTT-2701', 'Ticket outage', ''], // duplicate row
    ],
    '27 WFM': [
      [
        'Account',
        'Incoming Channel',
        'Detail Masalah',
        'Inbound Note',
        'First Respond',
        'DefAction',
        'Next_Dept',
        'TTID',
        'Remark/Outbond Note',
      ],
      ['00279999', '', 'ONT los merah refresh', 'Pelanggan lapor', '', '', '', 'TT-27', ''],
    ],
    '29 WFM': [
      [
        'Account',
        'Incoming Channel',
        'Detail Masalah',
        'Inbound Note',
        'First Respond',
        'DefAction',
        'Next_Dept',
        'TTID',
        'Remark/Outbond Note',
      ],
      ['00299999', '', 'Port OLT down eskalasi ke NOC', 'Cek OLT', '', '', '', 'TT-29', ''],
    ],
    Sheet3: [['', '', '']],
  };

  const sheetNames = Object.keys(sheetsData);
  const inspections = inspectWorkbookSheets(sheetNames, sheetsData, 11, 2026);

  // Sheet3 should be empty & ignored
  const sheet3 = inspections.find((s) => s.sheetName === 'Sheet3');
  assert.equal(sheet3?.isEmpty, true);
  assert.equal(sheet3?.day, null);

  // Date range 24..29 should include 24, 27 NTT, 27 WFM, 29 WFM and exclude 03 & Sheet3
  const inRange = filterSheetsByDateRange(inspections, 24, 29);
  assert.deepEqual(inRange, ['24', '27 NTT', '27 WFM', '29 WFM']);

  // Smart Router detects NTT vs HARIAN properly
  assert.equal(detectSheetRoute('27 NTT', sheetsData['27 NTT']), 'NTT');
  assert.equal(detectSheetRoute('27 WFM', sheetsData['27 WFM']), 'HARIAN');

  // Process range 24..29
  const routed = processSelectedWorkbookSheets({
    selectedSheetNames: inRange,
    inspections,
    sheetsData,
    fallbackTab: 'NTT',
    targetMonth: 11,
    targetYear: 2026,
    defaultUser: 'aanri',
    defaultTime: '10:30',
    autoFillEnabled: true,
    autoDedupLocal: true,
  });

  // NTT received sheet 24 (1 row) + 27 NTT (2 rows -> 1 deduped) = 2 rows total, 1 duplicate removed
  assert.equal(routed.byTab.NTT.rows.length, 2);
  assert.equal(routed.byTab.NTT.duplicatesRemoved, 1);
  assert.equal(routed.byTab.NTT.rows[1][0], '11/27/2026');
  assert.equal(routed.byTab.NTT.rows[1][2], 'NTT-2701'); // Swapped NTT ID to col C
  assert.equal(routed.byTab.NTT.rows[1][3], '00270001'); // Swapped Account to col D

  // HARIAN received 27 WFM + 29 WFM = 2 rows, each 33 cols, with dates from sheet names
  assert.equal(routed.byTab.HARIAN.rows.length, 2);
  assert.equal(routed.byTab.HARIAN.rows[0].length, 33);
  assert.equal(routed.byTab.HARIAN.rows[0][0], '11/27/2026'); // Date from "27 WFM"
  assert.equal(routed.byTab.HARIAN.rows[0][5], '00279999'); // Account mapped to Col F
  assert.equal(routed.byTab.HARIAN.rows[0][11], 'FCR');
  assert.equal(routed.byTab.HARIAN.rows[0][16], '48'); // WeekNum for 11/27/2026
  assert.equal(routed.byTab.HARIAN.rows[1][0], '11/29/2026'); // Date from "29 WFM"
  assert.equal(routed.byTab.HARIAN.rows[1][11], 'NOC'); // Escalation to NOC detected

  // Process sheet 03 to verify swapped date correction & tab-whitespace cleanup & dropped RefExtra
  const sheet03Routed = processSelectedWorkbookSheets({
    selectedSheetNames: ['03'],
    inspections,
    sheetsData,
    fallbackTab: 'NTT',
    targetMonth: 11,
    targetYear: 2026,
    defaultUser: 'aanri',
    defaultTime: '10:30',
    autoFillEnabled: true,
    autoDedupLocal: true,
  });
  assert.equal(sheet03Routed.correctedDateCount, 1);
  assert.equal(sheet03Routed.byTab.NTT.rows[0][0], '11/3/2026'); // Corrected from 2026-03-11
  assert.equal(sheet03Routed.byTab.NTT.rows[0][3], '00112233'); // Cleaned \t
  assert.equal(sheet03Routed.byTab.NTT.rows[0][5], 'Cek redaman'); // Cleaned \t
  assert.equal(sheet03Routed.byTab.NTT.rows[0].includes('DROP_ME'), false);
});

test('HIU & INFOCOM payload leading zero and formatWebhookResultMessage', () => {
  const hiuFilled = applyDeterministicAutoFill(
    'HIU',
    [['', '00881234', 'FRM-77', '001299', '']],
    { user: 'npamungkas', date: '11/30/2026' },
    true
  );
  const payload = buildWebhookPayload('HIU', 'Update HIU', hiuFilled.rows);
  assert.deepEqual(payload.rows[0], [
    '11/30/2026',
    "'00881234",
    'FRM-77',
    "'001299",
    'npamungkas',
  ]);

  assert.equal(
    formatWebhookResultMessage({
      inserted: 142,
      skipped: 38,
      sheet: 'NTT OUT & QUA',
    }),
    'Berhasil input 142 baris baru ke NTT OUT & QUA (38 baris duplikat dilewati)'
  );
  assert.equal(
    formatWebhookResultMessage({
      inserted: 15,
      skipped: 0,
      sheet: 'Update HIU',
    }),
    'Berhasil input 15 baris baru ke Update HIU'
  );
});

test('findDuplicateRowIndices uses exact GSheet keys: (InputBy+Account) for NTT/HARIAN and (Acc/Acc LN+User) for HIU/INFOCOM', () => {
  assert.equal(mentionsNocEscalation('eskalasi ke NOC'), true);
  assert.equal(mentionsNocEscalation('normal done'), false);

  const mapped = mapExcelRowsToSchema('NTT', [
    ['ACC', 'NTT ID', 'Remark/Outbond Note', 'Extra'],
    ['001', 'NTT-1', 'Done', 'Ignored'],
  ]);
  assert.equal(mapped.rows[0][2], 'NTT-1');
  assert.equal(mapped.rows[0][3], '001');

  // 1. NTT OUT & QUA: InputBy (col 1) + Account (col 3)
  const nttRows = [
    ['11/30/2026', 'aanri', 'NTT-1', '001234', 'OFM', 'Detail A', 'Ticket Verify', 'Done', 'FCR', 'Done'],
    ['11/30/2026', 'npamungkas', 'NTT-2', '001234', 'OFM', 'Detail B', 'Ticket Verify', 'Done', 'FCR', 'Done'], // same Account, different InputBy -> KEEP
    ['11/30/2026', 'aanri', 'NTT-3', '001234', 'OFM', 'Detail C', 'Ticket Verify', 'Done', 'FCR', 'Done'], // same InputBy AND Account -> DUPLICATE
  ];
  const nttDups = findDuplicateRowIndices('NTT', nttRows);
  assert.equal(nttDups.has(0), false);
  assert.equal(nttDups.has(1), false);
  assert.equal(nttDups.has(2), true);

  // 2. List Case Manual / HARIAN: InputBy (col 3) + Account (col 5)
  const makeHarian = (inputBy: string, account: string) => {
    const r = new Array<string>(33).fill('');
    r[3] = inputBy;
    r[5] = account;
    return r;
  };
  const harianDups = findDuplicateRowIndices('HARIAN', [
    makeHarian('aanri', '005511'),
    makeHarian('npamungkas', '005511'), // different InputBy -> KEEP
    makeHarian('AANRI', "'005511"), // same InputBy & Account (case/quote insensitive) -> DUPLICATE
  ]);
  assert.equal(harianDups.has(0), false);
  assert.equal(harianDups.has(1), false);
  assert.equal(harianDups.has(2), true);

  // 3. Update HIU: Acc (col 1) + User (col 4)
  const hiuDups = findDuplicateRowIndices('HIU', [
    ['11/30/2026', '00123', 'FRM-1', '0099', 'aanri'],
    ['11/30/2026', '00123', 'FRM-2', '0099', 'npamungkas'], // same Acc, different User -> KEEP
    ['11/30/2026', '00123', 'FRM-3', '0088', 'aanri'], // same Acc AND User -> DUPLICATE
  ]);
  assert.equal(hiuDups.has(0), false);
  assert.equal(hiuDups.has(1), false);
  assert.equal(hiuDups.has(2), true);

  // 4. Aktivasi Infocom: Acc LN (col 1) + User (col 4)
  const infocomDups = findDuplicateRowIndices('INFOCOM', [
    ['11/30/2026', '004412', '009910', '0051', 'aanri'],
    ['11/30/2026', '004412', '009911', '0052', 'npamungkas'], // same Acc LN, different User -> KEEP
    ['11/30/2026', '004412', '009912', '0053', 'aanri'], // same Acc LN AND User -> DUPLICATE
  ]);
  assert.equal(infocomDups.has(0), false);
  assert.equal(infocomDups.has(1), false);
  assert.equal(infocomDups.has(2), true);
});

test('normalizeAppsScriptUrl ensures /exec ending and resolveWebhookEndpoint routes HIU/INFOCOM to URL 1 and NTT/HARIAN to URL 2', () => {
  assert.equal(
    normalizeAppsScriptUrl('  https://script.google.com/macros/s/ABC123/dev  '),
    'https://script.google.com/macros/s/ABC123/exec'
  );
  assert.equal(
    normalizeAppsScriptUrl('https://script.google.com/macros/s/ABC123/dev/'),
    'https://script.google.com/macros/s/ABC123/exec'
  );
  assert.equal(
    normalizeAppsScriptUrl('https://script.google.com/macros/s/ABC123/exec/'),
    'https://script.google.com/macros/s/ABC123/exec'
  );
  assert.equal(
    normalizeAppsScriptUrl('https://script.google.com/macros/s/ABC123'),
    'https://script.google.com/macros/s/ABC123/exec'
  );
  assert.equal(
    normalizeAppsScriptUrl('https://script.google.com/macros/s/ABC123/dev?usp=sharing'),
    'https://script.google.com/macros/s/ABC123/exec?usp=sharing'
  );
  assert.equal(normalizeAppsScriptUrl('   '), '');

  const url1 = ' https://script.google.com/macros/s/hiu-url/dev ';
  const url2 = 'https://script.google.com/macros/s/harian-url/exec';

  assert.equal(
    resolveWebhookEndpoint('HIU', url1, url2).url,
    'https://script.google.com/macros/s/hiu-url/exec'
  );
  assert.equal(resolveWebhookEndpoint('HIU', url1, url2).wasNormalized, true);
  assert.equal(resolveWebhookEndpoint('HIU', url1, url2).slot, 'WEBHOOK_1');
  assert.equal(
    resolveWebhookEndpoint('INFOCOM', url1, url2).url,
    'https://script.google.com/macros/s/hiu-url/exec'
  );
  assert.equal(resolveWebhookEndpoint('INFOCOM', url1, url2).slot, 'WEBHOOK_1');

  assert.equal(resolveWebhookEndpoint('NTT', url1, url2).url, url2);
  assert.equal(resolveWebhookEndpoint('NTT', url1, url2).slot, 'WEBHOOK_2');
  assert.equal(resolveWebhookEndpoint('HARIAN', url1, url2).url, url2);
  assert.equal(resolveWebhookEndpoint('HARIAN', url1, url2).slot, 'WEBHOOK_2');

  const nttPayload = buildWebhookPayload('NTT', 'NTT OUT & QUA', [['11/30/2026', 'aanri', 'NTT-1', '00123']]);
  assert.equal(nttPayload.target, 'NTT');
  assert.equal(nttPayload.tabName, 'NTT OUT & QUA');
  assert.equal(nttPayload.rows[0].length, 10);
  assert.equal(nttPayload.rows[0][3], "'00123");

  const harianPayload = buildWebhookPayload('HARIAN', 'List Case Manual 2', [['11/30/2026', '09:00']]);
  assert.equal(harianPayload.target, 'HARIAN');
  assert.equal(harianPayload.tabName, 'List Case Manual 2');
  assert.equal(harianPayload.rows[0].length, 33);

  const infocomPayload = buildWebhookPayload('INFOCOM', 'Aktivasi Infocom', [['11/30/2026', '00991', '00881', '0077', 'aanri']]);
  assert.equal(infocomPayload.target, 'INFOCOM');
  assert.equal(infocomPayload.tabName, 'Aktivasi Infocom');
  assert.equal(infocomPayload.rows[0].length, 5);
  assert.deepEqual(infocomPayload.rows[0], ['11/30/2026', "'00991", "'00881", "'0077", 'aanri']);
});

test('parseAppsScriptResponse extracts sheet, inserted, startRow, skipped, and never swallows error messages', () => {
  const okRes = parseAppsScriptResponse({
    ok: true,
    status: 200,
    responseText: JSON.stringify({
      status: 'success',
      sheet: 'Update HIU',
      inserted: 4,
      startRow: 128,
      skipped: 1,
      message: 'Data berhasil ditambahkan',
    }),
    fallbackTabName: 'Update HIU',
    sentRowCount: 5,
  });
  assert.equal(okRes.ok, true);
  assert.equal(okRes.sheet, 'Update HIU');
  assert.equal(okRes.inserted, 4);
  assert.equal(okRes.startRow, 128);
  assert.equal(okRes.skipped, 1);
  assert.equal(okRes.message, 'Data berhasil ditambahkan');

  assert.equal(
    formatWebhookResultMessage({
      inserted: okRes.inserted,
      skipped: okRes.skipped,
      sheet: okRes.sheet,
      startRow: okRes.startRow,
    }),
    'Berhasil input 4 baris baru ke Update HIU (mulai baris #128, 1 baris duplikat dilewati)'
  );

  // Apps Script error JSON without the word "Webhook" must NOT be swallowed
  const errRes = parseAppsScriptResponse({
    ok: true,
    status: 200,
    responseText: JSON.stringify({
      status: 'error',
      sheet: 'List Case Manual 2',
      message: 'Sheet "List Case Manual 2" tidak ditemukan di spreadsheet target',
    }),
    fallbackTabName: 'List Case Manual 2',
    sentRowCount: 2,
  });
  assert.equal(errRes.ok, false);
  assert.equal(
    errRes.message,
    'Sheet "List Case Manual 2" tidak ditemukan di spreadsheet target'
  );

  // HTML response (e.g. Google login / wrong deployment permission) must report error
  const htmlRes = parseAppsScriptResponse({
    ok: true,
    status: 200,
    responseText: '<!DOCTYPE html><html><body>Sign in to Google</body></html>',
    fallbackTabName: 'NTT OUT & QUA',
    sentRowCount: 3,
  });
  assert.equal(htmlRes.ok, false);
  assert.match(htmlRes.message, /HTML bukan JSON/i);
});

test('WorkLog Excel edge cases: multiline/parenthetical headers, swapped 03/04 dates, dateless WFM sheets, and ghost-row removal', () => {
  // 1. Header cleaning with .replace(/\s+/g, ' ').trim() & parenthetical notes
  assert.equal(cleanHeaderName('Date\n\n'), 'Date');
  assert.equal(
    cleanHeaderName('Account \n(Jika WO Sameday/Data tidak terbaca)'),
    'Account (Jika WO Sameday/Data tidak terbaca)'
  );
  assert.equal(normalizeHeader('Date\n\n'), 'date');
  assert.equal(
    normalizeHeader('Account \n(Jika WO Sameday/Data tidak terbaca)'),
    'account'
  );

  const sheetsData: Record<string, unknown[][]> = {
    '03': [
      [
        'Date\n\n',
        'InputBy',
        'ACC',
        'NTT ID',
        'Incoming Channel',
        'Detail Masalah',
        'Inbound Note',
        'DefAction',
        'Next_Dept',
        'Remark/Outbond Note',
      ],
      ['2026-03-11', '', '00112233', 'NTT-301', '', 'Cek redaman', '', '', '', ''],
      // Empty template row with Date & InputBy prefilled but NO ACC and NO NTT ID -> MUST BE DROPPED
      ['2026-03-11', 'aanri', '', '', 'OFM', '', 'Ticket Verify', 'Done', 'FCR', ''],
    ],
    '04': [
      ['Date\n\n', 'InputBy', 'ACC', 'NTT ID', 'Detail Masalah', 'Remark/Outbond Note'],
      ['2026-04-11', '', '00114455', 'NTT-401', 'Verifikasi link', ''],
    ],
    '27 WFM': [
      [
        'Account \n(Jika WO Sameday/Data tidak terbaca)',
        'Incoming Channel',
        'Detail Masalah',
        'Inbound Note',
        'First Respond',
        'DefAction',
        'Next_Dept',
        'TTID',
        'Remark/Outbond Note',
      ],
      ['00271111', '', 'ONT los merah', 'Cek kabel', '', '', '', 'TT-2701', ''],
      // Blank template row -> MUST BE DROPPED
      ['', 'WFM', '', '', '-', 'Done', 'FCR', '', ''],
    ],
    '29 WFM': [
      [
        'Account \n(Jika WO Sameday/Data tidak terbaca)',
        'Incoming Channel',
        'Detail Masalah',
        'Inbound Note',
        'First Respond',
        'DefAction',
        'Next_Dept',
        'TTID',
        'Remark/Outbond Note',
      ],
      ['00291111', '', 'Reset ONT', 'Pelanggan konfirmasi', '', '', '', 'TT-2901', ''],
    ],
  };

  // Infer November 2026 from swapped dates 2026-03-11 / 2026-04-11 even without month in filename
  const inferred = inferTargetMonthYearFromWorkbook(Object.keys(sheetsData), sheetsData);
  assert.deepEqual(inferred, { month: 11, year: 2026 });

  const inspections = inspectWorkbookSheets(Object.keys(sheetsData), sheetsData, 11, 2026);
  // Ghost template rows are excluded from dataRowCount
  assert.equal(inspections.find((s) => s.sheetName === '03')?.dataRowCount, 1);
  assert.equal(inspections.find((s) => s.sheetName === '27 WFM')?.dataRowCount, 1);
  assert.equal(inspections.find((s) => s.sheetName === '27 WFM')?.route, 'HARIAN');
  assert.equal(inspections.find((s) => s.sheetName === '29 WFM')?.route, 'HARIAN');

  const routed = processSelectedWorkbookSheets({
    selectedSheetNames: Object.keys(sheetsData),
    inspections,
    sheetsData,
    fallbackTab: 'NTT',
    targetMonth: 11,
    targetYear: 2026,
    defaultUser: 'aanri',
    defaultTime: '09:15',
    autoFillEnabled: true,
    autoDedupLocal: true,
  });

  // NTT: 2 valid rows (03 + 04), ghost row dropped, dates corrected to 11/3/2026 and 11/4/2026
  assert.equal(routed.byTab.NTT.rows.length, 2);
  assert.equal(routed.byTab.NTT.rows[0][0], '11/3/2026');
  assert.equal(routed.byTab.NTT.rows[0][1], 'aanri');
  assert.equal(routed.byTab.NTT.rows[0][2], 'NTT-301');
  assert.equal(routed.byTab.NTT.rows[0][3], '00112233');
  assert.equal(routed.byTab.NTT.rows[1][0], '11/4/2026');

  // HARIAN: 27 WFM & 29 WFM mapped via parenthetical Account header -> Col F, Date from sheet name, InputBy = aanri, ghost row dropped
  assert.equal(routed.byTab.HARIAN.rows.length, 2);
  assert.equal(routed.byTab.HARIAN.rows[0][0], '11/27/2026');
  assert.equal(routed.byTab.HARIAN.rows[0][2], '11/27/2026');
  assert.equal(routed.byTab.HARIAN.rows[0][3], 'aanri');
  assert.equal(routed.byTab.HARIAN.rows[0][5], '00271111');
  assert.equal(routed.byTab.HARIAN.rows[1][0], '11/29/2026');
  assert.equal(routed.byTab.HARIAN.rows[1][3], 'aanri');
  assert.equal(routed.byTab.HARIAN.rows[1][5], '00291111');

  // buildWebhookPayload also drops any NTT row missing both ACC and NTT ID
  const payloadWithGhost = buildWebhookPayload('NTT', 'NTT OUT & QUA', [
    ['11/3/2026', 'aanri', '', '', 'OFM', '', 'Ticket Verify', 'Done', 'FCR', 'Done'],
    ['11/3/2026', 'aanri', 'NTT-301', '00112233', 'OFM', 'Cek redaman', 'Ticket Verify', 'Done', 'FCR', 'Done'],
  ]);
  assert.equal(payloadWithGhost.rows.length, 1);
  assert.equal(payloadWithGhost.rows[0][2], 'NTT-301');
  assert.equal(payloadWithGhost.rows[0][3], "'00112233");
});

test('normalizeAppsScriptUrl strips Markdown links, hidden characters, quotes, and rejects invalid non-URL text', () => {
  // Markdown [url](url) format
  assert.equal(
    normalizeAppsScriptUrl(
      '[https://script.google.com/macros/s/AKfycbwTEST123/exec](https://script.google.com/macros/s/AKfycbwTEST123/exec)'
    ),
    'https://script.google.com/macros/s/AKfycbwTEST123/exec'
  );

  // Markdown [label](url) with /dev and spaces
  assert.equal(
    normalizeAppsScriptUrl(
      '  [Webhook URL 2](https://script.google.com/macros/s/AKfycbzTEST456/dev)  '
    ),
    'https://script.google.com/macros/s/AKfycbzTEST456/exec'
  );

  // Hidden zero-width spaces, BOM, NBSP, angle brackets, newlines
  assert.equal(
    normalizeAppsScriptUrl(
      '\uFEFF\u200B <https://script.google.com/macros/s/AKfycbHidden/exec>\u00A0\n'
    ),
    'https://script.google.com/macros/s/AKfycbHidden/exec'
  );

  // Invalid non-URL string must return empty string
  assert.equal(normalizeAppsScriptUrl('not-a-valid-url'), '');
});

test('prepareWebhookDelivery strictly blocks 0-row sends, sanitizes Markdown URLs, and formats exact { target, tabName, rows } per route', () => {
  const dirtyUrl1 =
    '\u200B[https://script.google.com/macros/s/HIU_URL_1/dev](https://script.google.com/macros/s/HIU_URL_1/dev) ';
  const dirtyUrl2 =
    ' [Webhook 2](https://script.google.com/macros/s/HARIAN_URL_2/exec)\uFEFF';

  // 1. Empty table -> blocked with NO_ROWS
  const emptyCheck = prepareWebhookDelivery({
    tabKey: 'NTT',
    requestedTabName: 'NTT OUT & QUA',
    tableRows: [],
    webhookUrl1: dirtyUrl1,
    webhookUrl2: dirtyUrl2,
  });
  assert.equal(emptyCheck.ok, false);
  if (!emptyCheck.ok) {
    assert.equal(emptyCheck.reason, 'NO_ROWS');
    assert.equal(emptyCheck.rowCount, 0);
    assert.match(emptyCheck.message, /Tidak ada baris/i);
  }

  // 2. Unprocessed Notepad text with empty table -> blocked with reminder to process first
  const unprocessedCheck = prepareWebhookDelivery({
    tabKey: 'NTT',
    requestedTabName: 'NTT OUT & QUA',
    tableRows: [],
    webhookUrl1: dirtyUrl1,
    webhookUrl2: dirtyUrl2,
    hasUnprocessedRawText: true,
  });
  assert.equal(unprocessedCheck.ok, false);
  if (!unprocessedCheck.ok) {
    assert.equal(unprocessedCheck.reason, 'NO_ROWS');
    assert.match(unprocessedCheck.message, /Muat Langsung/i);
  }

  // 3. NTT with NF TC / NF IB tickets -> routes to Webhook URL 2 with exact target="NTT" & tabName="NTT OUT & QUA"
  const nttDelivery = prepareWebhookDelivery({
    tabKey: 'NTT',
    requestedTabName: '',
    tableRows: [
      ['11/30/2026', 'aanri', 'NTT-901', '00123456', 'OFM', 'NF TC - Cek redaman', 'Ticket Verify', 'Done', 'FCR', 'Done'],
      ['11/30/2026', 'aanri', 'NTT-902', '00654321', 'OFM', 'NF IB - Aktivasi', 'Ticket Verify', 'Done', 'FCR', 'Done'],
    ],
    webhookUrl1: dirtyUrl1,
    webhookUrl2: dirtyUrl2,
  });
  assert.equal(nttDelivery.ok, true);
  if (nttDelivery.ok) {
    assert.equal(nttDelivery.endpoint.slot, 'WEBHOOK_2');
    assert.equal(
      nttDelivery.endpoint.url,
      'https://script.google.com/macros/s/HARIAN_URL_2/exec'
    );
    assert.equal(nttDelivery.rowCount, 2);
    const parsed = JSON.parse(nttDelivery.requestBody);
    assert.equal(parsed.target, 'NTT');
    assert.equal(parsed.tabName, 'NTT OUT & QUA');
    assert.equal(parsed.rows.length, 2);
    assert.equal(parsed.rows[0][3], "'00123456");
  }

  // 4. HARIAN -> routes to Webhook URL 2 with target="HARIAN" & tabName="List Case Manual 2"
  const harianDelivery = prepareWebhookDelivery({
    tabKey: 'HARIAN',
    requestedTabName: 'List Case Manual 2',
    tableRows: [['11/30/2026', '10:00', '11/30/2026', 'aanri', '', '00279999']],
    webhookUrl1: dirtyUrl1,
    webhookUrl2: dirtyUrl2,
  });
  assert.equal(harianDelivery.ok, true);
  if (harianDelivery.ok) {
    assert.equal(harianDelivery.endpoint.slot, 'WEBHOOK_2');
    const parsed = JSON.parse(harianDelivery.requestBody);
    assert.equal(parsed.target, 'HARIAN');
    assert.equal(parsed.tabName, 'List Case Manual 2');
    assert.equal(parsed.rows.length, 1);
  }

  // 5. HIU & INFOCOM -> route to cleaned Webhook URL 1 with exact target & tabName
  const hiuDelivery = prepareWebhookDelivery({
    tabKey: 'HIU',
    requestedTabName: 'Update HIU',
    tableRows: [['11/30/2026', '001122', 'FRM-1', '0044', 'aanri']],
    webhookUrl1: dirtyUrl1,
    webhookUrl2: dirtyUrl2,
  });
  assert.equal(hiuDelivery.ok, true);
  if (hiuDelivery.ok) {
    assert.equal(hiuDelivery.endpoint.slot, 'WEBHOOK_1');
    assert.equal(
      hiuDelivery.endpoint.url,
      'https://script.google.com/macros/s/HIU_URL_1/exec'
    );
    const parsed = JSON.parse(hiuDelivery.requestBody);
    assert.equal(parsed.target, 'HIU');
    assert.equal(parsed.tabName, 'Update HIU');
    assert.equal(parsed.rows.length, 1);
  }

  const infocomDelivery = prepareWebhookDelivery({
    tabKey: 'INFOCOM',
    requestedTabName: 'Aktivasi Infocom',
    tableRows: [['11/30/2026', '008899', '007766', '0055', 'aanri']],
    webhookUrl1: dirtyUrl1,
    webhookUrl2: dirtyUrl2,
  });
  assert.equal(infocomDelivery.ok, true);
  if (infocomDelivery.ok) {
    assert.equal(infocomDelivery.endpoint.slot, 'WEBHOOK_1');
    const parsed = JSON.parse(infocomDelivery.requestBody);
    assert.equal(parsed.target, 'INFOCOM');
    assert.equal(parsed.tabName, 'Aktivasi Infocom');
    assert.equal(parsed.rows.length, 1);
  }

  assert.equal(resolveTargetTabName('NTT', 'anything'), 'NTT OUT & QUA');
  assert.equal(resolveTargetTabName('HIU', 'anything'), 'Update HIU');
  assert.equal(resolveTargetTabName('INFOCOM', 'anything'), 'Aktivasi Infocom');
  assert.equal(resolveTargetTabName('HARIAN', 'List Case Manual 2'), 'List Case Manual 2');
  assert.equal(resolveTargetTabName('HARIAN', ''), 'List Case Manual 2');
});

