import { GoogleGenAI, Type, ThinkingLevel } from '@google/genai';
import {
  TAB_DEFINITIONS,
  type AiAutoFillRequest,
  type AiAutoFillResponse,
  type TabKey,
} from '../src/types/sheets.ts';
import {
  applyDeterministicAutoFill,
  formatCurrentTimeHHmm,
  formatTodayMDYYYY,
  normalizeRowLength,
} from '../src/utils/sheetLogic.ts';

let cachedClient: GoogleGenAI | null = null;

function getGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey || apiKey === 'MY_GEMINI_API_KEY') {
    throw new Error(
      'GEMINI_API_KEY belum terkonfigurasi di server. Pastikan API key sudah diatur pada panel Settings > Secrets.'
    );
  }
  if (!cachedClient) {
    cachedClient = new GoogleGenAI({
      apiKey,
      httpOptions: {
        headers: {
          'User-Agent': 'aistudio-build',
        },
      },
    });
  }
  return cachedClient;
}

function buildTabInstructions(
  tabKey: TabKey,
  defaultDate: string,
  defaultTime: string,
  defaultUser: string,
  autoFillEnabled: boolean
): string {
  const def = TAB_DEFINITIONS[tabKey];
  const colListing = def.columns
    .map((name, idx) => `${idx}: ${name}`)
    .join('\n');

  const autoFillRuleBlock = autoFillEnabled
    ? getAutoFillRulesPrompt(tabKey, defaultDate, defaultTime, defaultUser)
    : `Mode Auto-Fill Status Selesai SEDANG NONAKTIF: hanya ekstrak dan rapikan data yang ada ke kolom yang tepat tanpa mengisi kolom kosong dengan nilai default status selesai.`;

  return `Anda adalah asisten operasional telekomunikasi (WFM / OFM / HIU / Infocom) yang sangat presisi untuk menyiapkan data bulk-input Google Sheets.

Target Tab: ${def.label} (${tabKey})
Jumlah kolom TEPAT: ${def.columns.length} kolom (indeks 0 sampai ${def.columns.length - 1}):
${colListing}

ATURAN WAJIB:
1. Setiap baris output pada array "values" HARUS memiliki panjang TEPAT ${def.columns.length} elemen string.
2. Pertahankan angka 0 di depan (leading zero) pada Account, Acc, Acc LN, Acc Infocom, Site ID, Form ID, WO_ID, TTID, NTT ID apa adanya (jangan hapus angka 0 di depan, jangan tambahkan tanda kutip sendiri karena sistem pengiriman yang akan menangani escape).
3. Jangan mengubah atau menghapus nilai yang sudah diberikan oleh user pada input, kecuali merapikan penempatan kolom yang jelas tertukar.
4. Untuk setiap baris, kembalikan juga array "aiFilledColumns" berisi daftar indeks kolom (integer 0..${def.columns.length - 1}) yang BARU diisi atau diringkas secara otomatis oleh AI (tidak tertulis langsung di input mentah).
5. Abaikan baris salam/header percakapan WA yang bukan data tiket (seperti "Selamat pagi", "Berikut laporan:", "Update HIU selesai:").

${autoFillRuleBlock}`;
}

function getAutoFillRulesPrompt(
  tabKey: TabKey,
  defaultDate: string,
  defaultTime: string,
  defaultUser: string,
  ): string {
  switch (tabKey) {
    case 'HARIAN':
      return `ATURAN AUTO-FILL STATUS SELESAI (HARIAN / WFM):
- Indeks 0 (Date) & Indeks 2 (Input Date): jika kosong isi "${defaultDate}".
- Indeks 1 (Time): jika kosong isi "${defaultTime}".
- Indeks 3 (InputBy): jika kosong isi "${defaultUser}".
- Indeks 6 (Incoming Channel): jika kosong isi "WFM".
- Indeks 9 (First Respond): jika kosong isi "-".
- Indeks 10 (DefAction): jika kosong isi "Done".
- Indeks 11 (Next_Dept): jika kosong isi "FCR", KECUALI jika Detail Masalah atau Inbound Note menyebut eskalasi ke NOC maka isi "NOC".
- Indeks 13 (Remark/Outbond Note): jika kosong, buat ringkasan sangat singkat status selesai dalam bahasa operasional Indonesia berdasarkan Detail Masalah / Inbound Note (contoh: "Done refresh ONT", "Done aktivasi", "Done update", "Done eskalasi NOC", atau "Done" jika tidak ada konteks).
- Indeks 16 (WeekNum): kosongkan saja atau hitung nomor minggu dari Date (sistem akan memverifikasi otomatis).
- Kolom 14..32 lainnya: biarkan string kosong "" jika tidak disebutkan di data input.`;

    case 'NTT':
      return `ATURAN AUTO-FILL STATUS SELESAI (NTT OUT & QUA):
- Indeks 0 (Date): jika kosong isi "${defaultDate}".
- Indeks 1 (InputBy): jika kosong isi "${defaultUser}".
- Indeks 2 (NTT ID) dan Indeks 3 (Account): pastikan NTT ID di indeks 2 dan Account/ACC di indeks 3 (tukar jika terbalik).
- Indeks 4 (Incoming Channel): jika kosong isi "OFM".
- Indeks 6 (Inbound Note): jika kosong isi "Ticket Verify".
- Indeks 7 (DefAction): jika kosong isi "Done".
- Indeks 8 (Next_Dept): jika kosong isi "FCR".
- Indeks 9 (Remark/Outbond Note): jika kosong, isi "Done update" atau ringkasan singkat penyelesaian tiket berdasarkan teks mentah (misal "Done verifikasi redaman normal", "Done cek link up").`;

    case 'HIU':
      return `ATURAN AUTO-FILL STATUS SELESAI (UPDATE HIU):
- Ekstrak kolom Acc (indeks 1), Form ID (indeks 2), dan Site ID (indeks 3) dari teks bebas Notepad / chat WA ke posisi yang benar.
- Indeks 0 (Date): jika kosong isi "${defaultDate}".
- Indeks 4 (User): jika kosong isi "${defaultUser}" sebagai penanda tiket HIU selesai diupdate.`;

    case 'INFOCOM':
      return `ATURAN AUTO-FILL STATUS SELESAI (AKTIVASI INFOCOM):
- Rapikan posisi Acc LN (indeks 1), Acc Infocom (indeks 2), dan Site ID (indeks 3) dari teks mentah Notepad / chat WA.
- Indeks 0 (Tanggal): jika kosong isi "${defaultDate}".
- Indeks 4 (User): jika kosong isi "${defaultUser}".`;
  }
}

export async function runGeminiAutoFill(
  req: AiAutoFillRequest
): Promise<AiAutoFillResponse> {
  const { tabKey, rawText, existingRows, defaults, autoFillEnabled } = req;
  const def = TAB_DEFINITIONS[tabKey];
  if (!def) {
    throw new Error(`Tab operasional tidak dikenali: ${String(tabKey)}`);
  }

  const colCount = def.columns.length;
  const defaultDate = defaults.date?.trim() || formatTodayMDYYYY();
  const defaultTime = defaults.time?.trim() || formatCurrentTimeHHmm();
  const defaultUser = defaults.user?.trim() || '';

  const trimmedRaw = (rawText ?? '').trim();
  const cleanExisting = Array.isArray(existingRows)
    ? existingRows
        .map((r) => normalizeRowLength(Array.isArray(r) ? r : [], colCount))
        .filter((r) => r.some((c) => c !== ''))
    : [];

  if (!trimmedRaw && cleanExisting.length === 0) {
    return {
      rows: [],
      aiFilled: [],
      summary: 'Tidak ada data input untuk diproses.',
      aiUsed: false,
    };
  }

  const ai = getGeminiClient();

  const userPayloadParts: string[] = [];
  if (cleanExisting.length > 0) {
    userPayloadParts.push(
      `BARIS TABEL YANG SUDAH ADA (dari Excel/Tabel saat ini, lengkapi kolom kosongnya saja tanpa mengubah sel yang sudah terisi):\n${JSON.stringify(cleanExisting)}`
    );
  }
  if (trimmedRaw) {
    userPayloadParts.push(
      `TEKS MENTAH NOTEPAD / CHAT WA UNTUK DIEKSTRAK & DILENGKAPI:\n"""\n${trimmedRaw}\n"""`
    );
  }

  const systemInstruction = buildTabInstructions(
    tabKey,
    defaultDate,
    defaultTime,
    defaultUser,
    autoFillEnabled
  );

  const response = await ai.models.generateContent({
    model: 'gemini-4-hydrogen',
    contents: userPayloadParts.join('\n\n'),
    config: {
      systemInstruction,
      thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
      responseMimeType: 'application/json',
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          rows: {
            type: Type.ARRAY,
            description: 'Daftar baris operasional hasil ekstraksi dan auto-fill.',
            items: {
              type: Type.OBJECT,
              properties: {
                values: {
                  type: Type.ARRAY,
                  description: `Array string dengan panjang tepat ${colCount} sesuai urutan kolom tab.`,
                  items: { type: Type.STRING },
                },
                aiFilledColumns: {
                  type: Type.ARRAY,
                  description:
                    'Indeks kolom (0-based) yang diisi/diringkas otomatis oleh AI pada baris ini.',
                  items: { type: Type.INTEGER },
                },
              },
              required: ['values', 'aiFilledColumns'],
            },
          },
          summary: {
            type: Type.STRING,
            description: 'Ringkasan singkat 1 kalimat dalam bahasa Indonesia tentang hasil pemrosesan.',
          },
        },
        required: ['rows', 'summary'],
      },
    },
  });

  const text = (response.text ?? '').trim();
  if (!text) {
    throw new Error('Gemini mengembalikan respons kosong. Silakan coba lagi.');
  }

  let parsed: {
    rows?: Array<{ values?: string[]; aiFilledColumns?: number[] }>;
    summary?: string;
  };
  try {
    parsed = JSON.parse(text);
  } catch {
    throw new Error('Format JSON dari Gemini tidak valid. Silakan coba lagi.');
  }

  const aiRowsRaw = Array.isArray(parsed.rows) ? parsed.rows : [];
  const normalizedRows: string[][] = [];
  const aiMask: boolean[][] = [];

  for (let i = 0; i < aiRowsRaw.length; i++) {
    const item = aiRowsRaw[i];
    const rowVals = normalizeRowLength(
      Array.isArray(item?.values) ? item.values : [],
      colCount
    );
    const mask = new Array<boolean>(colCount).fill(false);

    // Mark columns reported by AI as auto-filled
    if (Array.isArray(item?.aiFilledColumns)) {
      for (const colIdx of item.aiFilledColumns) {
        if (
          typeof colIdx === 'number' &&
          colIdx >= 0 &&
          colIdx < colCount &&
          rowVals[colIdx] !== ''
        ) {
          mask[colIdx] = true;
        }
      }
    }

    // If this row corresponds to an existing row, guarantee any previously-empty cell that is now non-empty is marked AI-filled,
    // and ensure non-empty original cells were not accidentally erased.
    if (i < cleanExisting.length) {
      const orig = cleanExisting[i];
      for (let c = 0; c < colCount; c++) {
        if (orig[c] && !rowVals[c]) {
          rowVals[c] = orig[c];
          mask[c] = false;
        } else if (!orig[c] && rowVals[c]) {
          mask[c] = true;
        } else if (orig[c] && orig[c] === rowVals[c]) {
          mask[c] = false;
        }
      }
    }

    if (rowVals.some((cell) => cell !== '')) {
      normalizedRows.push(rowVals);
      aiMask.push(mask);
    }
  }

  // Run deterministic post-processing so Date/Time/InputBy/Channel/DefAction/Next_Dept/WeekNum rules are 100% enforced
  const finalResult = applyDeterministicAutoFill(
    tabKey,
    normalizedRows,
    { user: defaultUser, date: defaultDate, time: defaultTime },
    autoFillEnabled,
    aiMask
  );

  return {
    rows: finalResult.rows,
    aiFilled: finalResult.aiFilled,
    summary:
      parsed.summary?.trim() ||
      `Berhasil memproses ${finalResult.rows.length} baris untuk ${def.shortLabel}.`,
    aiUsed: true,
  };
}
