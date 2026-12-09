import type { ColumnDefinition, ColumnPreset, SystemFieldKey } from '../types';

export const COLUMN_PRESETS: ColumnPreset[] = [
  {
    id: 'hakmilik-kppu',
    label: 'Hakmilik Tanah (KPPU)',
    description: 'Medan piawai untuk geran hakmilik, carian rasmi, dan rekod tanah.',
    columns: [
      {
        name: 'No. Hakmilik',
        description: 'Nombor hakmilik penuh seperti Geran / HSM / PN / PM (contoh: GRN 12345)',
        systemKey: 'none',
      },
      {
        name: 'Jenis Hakmilik',
        description: 'Jenis pegangan atau hakmilik (contoh: Geran Kekal, Pajakan Negeri, HSM)',
        systemKey: 'none',
      },
      {
        name: 'No. Lot / PT',
        description: 'Nombor Lot atau nombor PT tanah',
        systemKey: 'none',
      },
      {
        name: 'Mukim / Bandar',
        description: 'Nama mukim, bandar, atau pekan',
        systemKey: 'none',
      },
      {
        name: 'Daerah',
        description: 'Nama daerah pentadbiran tanah',
        systemKey: 'none',
      },
      {
        name: 'Negeri',
        description: 'Nama negeri di Malaysia',
        systemKey: 'none',
      },
      {
        name: 'Keluasan',
        description: 'Keluasan tanah berserta unit (hektar atau meter persegi)',
        systemKey: 'none',
      },
      {
        name: 'Nama Pemilik',
        description: 'Nama penuh pemilik berdaftar atau syarikat',
        systemKey: 'none',
      },
      {
        name: 'No. KP / Pendaftaran',
        description: 'Nombor kad pengenalan atau nombor pendaftaran syarikat pemilik',
        systemKey: 'none',
      },
      {
        name: 'Tarikh Daftar',
        description: 'Tarikh pendaftaran hakmilik atau tarikh dokumen',
        systemKey: 'none',
      },
      {
        name: 'Catatan / Syarat',
        description: 'Kategori kegunaan tanah, syarat nyata, atau sekatan kepentingan ringkas',
        systemKey: 'none',
      },
      {
        name: 'Nama Fail PDF',
        description: 'Diisi automatik daripada nama fail Google Drive',
        systemKey: 'fileName',
      },
      {
        name: 'ID Fail Drive',
        description: 'Diisi automatik untuk elak rekod berganda',
        systemKey: 'fileId',
      },
      {
        name: 'Tarikh Kemaskini',
        description: 'Tarikh dan masa baris ini dikemaskini',
        systemKey: 'updatedAt',
      },
    ],
  },
  {
    id: 'invois-resit',
    label: 'Invois & Resit Kewangan',
    description: 'Sesuai untuk pengebilan, resit pembekal, dan tuntutan perbelanjaan.',
    columns: [
      {
        name: 'No. Invois / Resit',
        description: 'Nombor rujukan invois atau resit rasmi',
        systemKey: 'none',
      },
      {
        name: 'Tarikh Dokumen',
        description: 'Tarikh invois atau resit dikeluarkan (DD/MM/YYYY)',
        systemKey: 'none',
      },
      {
        name: 'Nama Pembekal',
        description: 'Nama syarikat atau penjual yang mengeluarkan dokumen',
        systemKey: 'none',
      },
      {
        name: 'Perihalan Ringkas',
        description: 'Ringkasan item atau perkhidmatan utama',
        systemKey: 'none',
      },
      {
        name: 'Jumlah (RM)',
        description: 'Jumlah keseluruhan bayaran dalam angka termasuk mata wang',
        systemKey: 'none',
      },
      {
        name: 'Nama Fail PDF',
        description: 'Diisi automatik daripada nama fail Google Drive',
        systemKey: 'fileName',
      },
      {
        name: 'ID Fail Drive',
        description: 'Diisi automatik untuk elak rekod berganda',
        systemKey: 'fileId',
      },
    ],
  },
  {
    id: 'surat-rasmi',
    label: 'Daftar Surat & Permohonan',
    description: 'Sesuai untuk surat masuk/keluar, minit mesyuarat, dan borang rasmi.',
    columns: [
      {
        name: 'No. Rujukan Surat',
        description: 'Nombor rujukan rasmi pada kepala surat atau borang',
        systemKey: 'none',
      },
      {
        name: 'Tarikh Surat',
        description: 'Tarikh surat dikeluarkan',
        systemKey: 'none',
      },
      {
        name: 'Pengirim / Agensi',
        description: 'Nama jabatan, organisasi, atau individu pengirim',
        systemKey: 'none',
      },
      {
        name: 'Penerima',
        description: 'Nama penerima atau bahagian yang ditujukan',
        systemKey: 'none',
      },
      {
        name: 'Tajuk / Perkara',
        description: 'Tajuk utama atau perkara surat',
        systemKey: 'none',
      },
      {
        name: 'Ringkasan Tindakan',
        description: 'Ringkasan keputusan atau tindakan yang diperlukan',
        systemKey: 'none',
      },
      {
        name: 'Nama Fail PDF',
        description: 'Diisi automatik daripada nama fail Google Drive',
        systemKey: 'fileName',
      },
      {
        name: 'ID Fail Drive',
        description: 'Diisi automatik untuk elak rekod berganda',
        systemKey: 'fileId',
      },
    ],
  },
];

export function inferSystemKey(headerName: string): SystemFieldKey {
  const lower = headerName.trim().toLowerCase();
  if (
    lower === 'id fail drive' ||
    lower === 'drive file id' ||
    lower === 'file id' ||
    lower === 'id fail'
  ) {
    return 'fileId';
  }
  if (
    lower === 'nama fail pdf' ||
    lower === 'nama fail' ||
    lower === 'file name' ||
    lower === 'filename' ||
    lower === 'sumber fail'
  ) {
    return 'fileName';
  }
  if (
    lower === 'tarikh kemaskini' ||
    lower === 'tarikh dikemaskini' ||
    lower === 'updated at' ||
    lower === 'synced at'
  ) {
    return 'updatedAt';
  }
  return 'none';
}

export function createColumnsFromHeaders(
  headers: string[],
  existingColumns?: ColumnDefinition[]
): ColumnDefinition[] {
  const existingMap = new Map(
    (existingColumns ?? []).map((c) => [c.name.trim().toLowerCase(), c])
  );

  return headers
    .map((h) => h.trim())
    .filter(Boolean)
    .map((name, idx) => {
      const prev = existingMap.get(name.toLowerCase());
      return {
        id: prev?.id ?? `col_${idx}_${Date.now()}`,
        name,
        description: prev?.description ?? '',
        systemKey: prev?.systemKey ?? inferSystemKey(name),
      };
    });
}

export function createColumnsFromPreset(preset: ColumnPreset): ColumnDefinition[] {
  return preset.columns.map((c, idx) => ({
    id: `${preset.id}_${idx}_${Date.now()}`,
    name: c.name,
    description: c.description,
    systemKey: c.systemKey,
  }));
}
