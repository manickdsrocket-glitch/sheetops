import { TabKey } from '../types/sheets';

export const SAMPLE_RAW_TEXT: Record<TabKey, string> = {
  HARIAN: `WO-88412 | Acc 00512904 | Refresh ONT pelanggan los merah, sudah normal kembali | TTID TT2026113001
WO-88419 | Acc 00741022 | Aktivasi paket baru 100Mbps, modem sudah online | TTID TT2026113002
WO-88425 | Acc 00931105 | Link down massal port OLT, perlu eskalasi ke NOC | TTID TT2026113003`,

  NTT: `NTT-991042 | Acc 00412088 | Cek kualitas redaman tinggi, sudah normal -19 dBm
NTT-991058 | Acc 00623411 | Ticket outage area Bekasi Timur, verifikasi link up`,

  HIU: `Update HIU selesai:
Acc 00314455 Form ID HIU-2026-441 Site ID 001089
Acc 00981120 / Form HIU-2026-442 / Site 002340
Acc 00314455 Form ID HIU-2026-441 Site ID 001089`,

  INFOCOM: `Aktivasi Infocom hari ini:
Acc LN 00441209 | Acc Infocom 00991021 | Site ID 005120
Acc LN 00441288 - Acc Infocom 00991055 - Site 005199`,
};
