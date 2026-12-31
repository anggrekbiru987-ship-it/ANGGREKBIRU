import * as XLSX from 'xlsx';
import type {
  CashKind,
  CashTransactionInput,
  StatusBayar,
  UtilitySettings,
  WaterMeterInput,
} from '../types';
import { FIELD_LIMITS } from '../types';
import { clampAmount, hitungTagihan, parseLooseNumber } from './terbilang';

export type FieldKey =
  | 'no'
  | 'nama'
  | 'alamat'
  | 'meterAwal'
  | 'meterAkhir'
  | 'pemakaian'
  | 'gol'
  | 'tarif'
  | 'lampu'
  | 'admin'
  | 'tagihan'
  | 'tunggakan'
  | 'statusBayar'
  | 'terbilang'
  | 'periode';

export const TARGET_FIELDS: { key: FieldKey; label: string; required?: boolean; aliases: string[] }[] = [
  { key: 'no', label: 'No', required: true, aliases: ['no', 'no.', 'nomor', 'no pelanggan', 'id', 'kode', 'urut', 'no urut'] },
  { key: 'nama', label: 'Nama', required: true, aliases: ['nama', 'nama pelanggan', 'pelanggan', 'name', 'pemilik'] },
  { key: 'alamat', label: 'Alamat', aliases: ['alamat', 'lokasi', 'rt/rw', 'rt', 'blok', 'address'] },
  { key: 'meterAwal', label: 'Meter Awal', aliases: ['meter awal', 'm. awal', 'm awal', 'awal', 'angka awal', 'stand awal', 'meter_awal'] },
  { key: 'meterAkhir', label: 'Meter Akhir', aliases: ['meter akhir', 'm. akhir', 'm akhir', 'akhir', 'angka akhir', 'stand akhir', 'meter_akhir'] },
  { key: 'pemakaian', label: 'Pemakaian', aliases: ['pemakaian', 'pakai', 'volume', 'kubik', 'm3', 'm³', 'usage'] },
  { key: 'gol', label: 'Gol', aliases: ['gol', 'gol.', 'golongan', 'tarif gol', 'kategori', 'group'] },
  { key: 'tarif', label: 'Tarif', aliases: ['tarif', 'harga', 'harga/m3', 'harga per m3', 'rate', 'biaya/m3'] },
  { key: 'lampu', label: 'Lampu', aliases: ['lampu', 'iuran lampu', 'penerangan', 'pju', 'biaya lampu'] },
  { key: 'admin', label: 'Admin', aliases: ['admin', 'biaya admin', 'administrasi', 'beban', 'abodemen'] },
  { key: 'tagihan', label: 'Tagihan', aliases: ['tagihan', 'total', 'total tagihan', 'jumlah', 'bayar', 'total bayar'] },
  { key: 'tunggakan', label: 'Tunggakan', aliases: ['tunggakan', 'sisa', 'piutang', 'hutang', 'arrears', 'tunggakan lalu'] },
  { key: 'statusBayar', label: 'Status Bayar', aliases: ['status', 'status bayar', 'lunas', 'keterangan bayar', 'ket bayar'] },
  { key: 'terbilang', label: 'Terbilang', aliases: ['terbilang', 'huruf', 'words'] },
  { key: 'periode', label: 'Periode', aliases: ['periode', 'bulan', 'bln', 'masa', 'period'] },
];

export function autoDetectMapping(headers: string[]): Record<FieldKey, string> {
  const mapping = {} as Record<FieldKey, string>;
  const used = new Set<string>();

  const normalize = (s: string) =>
    s.toLowerCase().replace(/[^a-z0-9]/g, ' ').replace(/\s+/g, ' ').trim();

  for (const field of TARGET_FIELDS) {
    mapping[field.key] = '';
    for (const h of headers) {
      if (used.has(h)) continue;
      const nh = normalize(h);
      if (field.aliases.includes(nh)) {
        mapping[field.key] = h;
        used.add(h);
        break;
      }
    }
  }

  for (const field of TARGET_FIELDS) {
    if (mapping[field.key]) continue;
    for (const h of headers) {
      if (used.has(h)) continue;
      const nh = normalize(h);
      if (field.aliases.some((alias) => alias.length >= 3 && nh.includes(alias))) {
        mapping[field.key] = h;
        used.add(h);
        break;
      }
    }
  }

  return mapping;
}

export function extractSheetRows(
  wb: XLSX.WorkBook,
  sheetName: string,
  headerIdx: number
): { headers: string[]; rawRows: Record<string, unknown>[]; mapping: Record<FieldKey, string> } {
  const ws = wb.Sheets[sheetName];
  if (!ws) {
    return { headers: [], rawRows: [], mapping: {} as Record<FieldKey, string> };
  }
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  if (matrix.length === 0) {
    return { headers: [], rawRows: [], mapping: {} as Record<FieldKey, string> };
  }

  const safeHeaderRow = Math.min(headerIdx, Math.max(0, matrix.length - 1));
  const headerCells = (matrix[safeHeaderRow] ?? []).map((cell, i) => {
    const text = String(cell ?? '').trim();
    return text || `Kolom ${i + 1}`;
  });

  const uniqueHeaders: string[] = [];
  const counts = new Map<string, number>();
  for (const h of headerCells) {
    const c = counts.get(h) ?? 0;
    counts.set(h, c + 1);
    uniqueHeaders.push(c === 0 ? h : `${h} (${c + 1})`);
  }

  const rows: Record<string, unknown>[] = [];
  for (let r = safeHeaderRow + 1; r < matrix.length; r++) {
    const arr = matrix[r] ?? [];
    const hasAny = arr.some((v) => String(v ?? '').trim() !== '');
    if (!hasAny) continue;
    const obj: Record<string, unknown> = {};
    uniqueHeaders.forEach((h, c) => {
      obj[h] = arr[c] ?? '';
    });
    rows.push(obj);
  }

  return {
    headers: uniqueHeaders,
    rawRows: rows,
    mapping: autoDetectMapping(uniqueHeaders),
  };
}

export function parseWorkbookFromBuffer(buffer: ArrayBuffer): {
  workbook: XLSX.WorkBook;
  preferredSheet: string;
  headerRowIndex: number;
  headers: string[];
  rawRows: Record<string, unknown>[];
  mapping: Record<FieldKey, string>;
} {
  const wb = XLSX.read(buffer, { type: 'array' });
  if (!wb.SheetNames.length) {
    throw new Error('File Excel tidak memiliki sheet yang dapat dibaca.');
  }

  const preferred =
    wb.SheetNames.find((s) => s.toLowerCase().includes('data2025')) ??
    wb.SheetNames.find((s) => s.toLowerCase().includes('data')) ??
    wb.SheetNames[0];

  const ws = wb.Sheets[preferred];
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  let bestRow = 0;
  let bestScore = -1;
  for (let i = 0; i < Math.min(6, matrix.length); i++) {
    const line = (matrix[i] ?? []).map((v) => String(v ?? '').toLowerCase());
    let score = 0;
    if (line.some((c) => c === 'no' || c.includes('nomor'))) score += 2;
    if (line.some((c) => c.includes('nama'))) score += 2;
    if (line.some((c) => c.includes('alamat'))) score += 1;
    if (line.some((c) => c.includes('awal') || c.includes('akhir'))) score += 2;
    if (line.some((c) => c.includes('tagihan') || c.includes('tarif'))) score += 1;
    if (score > bestScore) {
      bestScore = score;
      bestRow = i;
    }
  }

  const extracted = extractSheetRows(wb, preferred, bestRow);
  return {
    workbook: wb,
    preferredSheet: preferred,
    headerRowIndex: bestRow,
    ...extracted,
  };
}

export function mapRowsToInputs(
  rawRows: Record<string, unknown>[],
  mapping: Record<FieldKey, string>,
  defaultPeriode: string,
  autoCalculate: boolean,
  settings: UtilitySettings
): WaterMeterInput[] {
  if (rawRows.length === 0) return [];
  const results: WaterMeterInput[] = [];

  rawRows.forEach((row, idx) => {
    const getStr = (k: FieldKey) => {
      const col = mapping[k];
      return col ? String(row[col] ?? '').trim() : '';
    };

    const namaRaw = getStr('nama');
    const noRaw = getStr('no');

    if (!namaRaw && !noRaw) return;
    if (/^(total|jumlah|grand total|rata-rata)$/i.test(namaRaw) || /^(total|jumlah)$/i.test(noRaw)) {
      return;
    }

    const meterAwal = clampAmount(mapping.meterAwal ? parseLooseNumber(row[mapping.meterAwal]) : 0);
    const akhirParsed = mapping.meterAkhir ? parseLooseNumber(row[mapping.meterAkhir]) : null;
    const meterAkhir = akhirParsed === null ? null : clampAmount(akhirParsed);

    const gol = getStr('gol') || 'R1';
    const golMatch = settings.tarifGolongan.find(
      (t) => t.gol.toLowerCase() === gol.toLowerCase()
    );
    const tarifParsed = mapping.tarif ? parseLooseNumber(row[mapping.tarif]) : null;
    const tarif = tarifParsed !== null ? clampAmount(tarifParsed) : (golMatch?.tarif ?? 2500);

    const lampuParsed = mapping.lampu ? parseLooseNumber(row[mapping.lampu]) : null;
    const lampu = lampuParsed !== null ? clampAmount(lampuParsed) : settings.defaultLampu;

    const adminParsed = mapping.admin ? parseLooseNumber(row[mapping.admin]) : null;
    const admin = adminParsed !== null ? clampAmount(adminParsed) : settings.defaultAdmin;

    const pemakaianParsed = mapping.pemakaian ? parseLooseNumber(row[mapping.pemakaian]) : null;
    const tagihanParsed = mapping.tagihan ? parseLooseNumber(row[mapping.tagihan]) : null;
    const tunggakanParsed = mapping.tunggakan ? parseLooseNumber(row[mapping.tunggakan]) : null;
    const tunggakan = tunggakanParsed !== null ? clampAmount(tunggakanParsed) : 0;
    const statusRaw = getStr('statusBayar').toLowerCase();
    const statusBayar: StatusBayar =
      statusRaw.includes('lunas') && !statusRaw.includes('belum')
        ? 'lunas'
        : statusRaw === 'paid' || statusRaw === 'sudah'
          ? 'lunas'
          : 'belum';
    const terbilangRaw = getStr('terbilang');
    const periode = getStr('periode') || defaultPeriode.trim() || settings.periodeAktif;

    const calc = hitungTagihan({ meterAwal, meterAkhir, tarif, lampu, admin, tunggakan });

    results.push({
      no: noRaw || String(idx + 1).padStart(3, '0'),
      nama: namaRaw || `Pelanggan ${idx + 1}`,
      alamat: getStr('alamat'),
      meterAwal,
      meterAkhir,
      pemakaian: autoCalculate || pemakaianParsed === null ? calc.pemakaian : clampAmount(pemakaianParsed),
      gol,
      tarif,
      lampu,
      admin,
      tagihan: autoCalculate || tagihanParsed === null ? calc.tagihan : clampAmount(tagihanParsed),
      tunggakan,
      statusBayar,
      terbilang: autoCalculate || !terbilangRaw ? calc.terbilang : terbilangRaw,
      periode,
    });
  });

  return results;
}

export function normalizeExcelLink(rawUrl: string): { fetchUrl: string; displayName: string } {
  const raw = rawUrl.trim();
  if (!raw) {
    throw new Error('Masukkan tautan (URL) file Excel atau Google Sheets terlebih dahulu.');
  }

  let parsed: URL;
  try {
    parsed = new URL(raw);
  } catch {
    throw new Error('Format tautan tidak valid. Pastikan diawali dengan https:// atau http://');
  }

  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    throw new Error('Hanya tautan https:// atau http:// yang didukung.');
  }

  let fetchUrl = parsed.toString();
  let displayName = decodeURIComponent(parsed.pathname.split('/').pop() || 'Excel dari Link');

  const gsMatch = fetchUrl.match(/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  if (gsMatch) {
    const gidMatch = fetchUrl.match(/[?#&]gid=(\d+)/);
    fetchUrl = `https://docs.google.com/spreadsheets/d/${gsMatch[1]}/export?format=xlsx${
      gidMatch ? `&gid=${gidMatch[1]}` : ''
    }`;
    displayName = 'Google_Sheets.xlsx';
  }

  return { fetchUrl, displayName };
}

export function withCacheBust(url: string): string {
  try {
    const u = new URL(url);
    u.searchParams.set('_t', String(Date.now()));
    return u.toString();
  } catch {
    return url;
  }
}

export function computeInputsSignature(inputs: WaterMeterInput[]): string {
  return JSON.stringify(
    inputs.map((r) => [
      r.no,
      r.nama,
      r.alamat,
      r.meterAwal,
      r.meterAkhir,
      r.pemakaian,
      r.gol,
      r.tarif,
      r.lampu,
      r.admin,
      r.tagihan,
      r.tunggakan ?? 0,
      r.statusBayar ?? 'belum',
      r.periode,
    ])
  );
}

export interface ExcelSyncConfig {
  url: string;
  enabled: boolean;
  intervalSec: number;
  autoCalculate: boolean;
  mode: 'replace_period' | 'replace_all';
  lastSyncAt: string | null;
  lastSignature: string | null;
}

export const DEFAULT_EXCEL_SYNC_CONFIG: ExcelSyncConfig = {
  url: '',
  enabled: false,
  intervalSec: 60,
  autoCalculate: true,
  mode: 'replace_period',
  lastSyncAt: null,
  lastSignature: null,
};

function getSyncStorageKey(uid: string): string {
  return `tirtameter_excel_sync_${uid}`;
}

export function loadExcelSyncConfig(uid: string): ExcelSyncConfig {
  if (!uid) return { ...DEFAULT_EXCEL_SYNC_CONFIG };
  try {
    const raw = window.localStorage.getItem(getSyncStorageKey(uid));
    if (!raw) return { ...DEFAULT_EXCEL_SYNC_CONFIG };
    const parsed = JSON.parse(raw) as Partial<ExcelSyncConfig>;
    return {
      url: typeof parsed.url === 'string' ? parsed.url : '',
      enabled: Boolean(parsed.enabled),
      intervalSec: [30, 60, 300].includes(Number(parsed.intervalSec))
        ? Number(parsed.intervalSec)
        : 60,
      autoCalculate: parsed.autoCalculate !== false,
      mode: parsed.mode === 'replace_all' ? 'replace_all' : 'replace_period',
      lastSyncAt: typeof parsed.lastSyncAt === 'string' ? parsed.lastSyncAt : null,
      lastSignature: typeof parsed.lastSignature === 'string' ? parsed.lastSignature : null,
    };
  } catch {
    return { ...DEFAULT_EXCEL_SYNC_CONFIG };
  }
}

export function saveExcelSyncConfig(uid: string, cfg: ExcelSyncConfig): void {
  if (!uid) return;
  try {
    window.localStorage.setItem(getSyncStorageKey(uid), JSON.stringify(cfg));
  } catch {
    // Ignore storage quota errors
  }
}

export type CashFieldKey =
  | 'tanggal'
  | 'keterangan'
  | 'qty'
  | 'hargaSatuan'
  | 'jumlah'
  | 'kategori'
  | 'jenis'
  | 'periode';

export const CASH_TARGET_FIELDS: { key: CashFieldKey; label: string; aliases: string[] }[] = [
  { key: 'tanggal', label: 'Tanggal', aliases: ['tanggal', 'tgl', 'date', 'waktu'] },
  {
    key: 'keterangan',
    label: 'Uraian',
    aliases: ['uraian', 'keterangan', 'ket', 'deskripsi', 'transaksi', 'rincian', 'description', 'nama barang'],
  },
  { key: 'qty', label: 'Jml', aliases: ['jml', 'qty', 'jumlah item', 'kuantitas', 'volume', 'unit', 'pcs', 'banyak'] },
  { key: 'hargaSatuan', label: 'Harga', aliases: ['harga', 'harga satuan', 'satuan', 'price', 'tarif'] },
  {
    key: 'jumlah',
    label: 'Total',
    aliases: ['total', 'nominal', 'jumlah', 'subtotal', 'nilai', 'biaya', 'amount', 'rp'],
  },
  {
    key: 'kategori',
    label: 'Jenis Biaya',
    aliases: ['jenis biaya', 'kategori', 'pos', 'akun', 'category', 'kelompok'],
  },
  {
    key: 'jenis',
    label: 'Jenis (Masuk/Keluar)',
    aliases: ['jenis', 'tipe', 'arus', 'type', 'masuk keluar', 'debet kredit', 'dk'],
  },
  { key: 'periode', label: 'Periode', aliases: ['periode', 'bulan', 'bln', 'period'] },
];

const BULAN_INDO_MAP: Record<string, string> = {
  januari: '01',
  jan: '01',
  februari: '02',
  feb: '02',
  maret: '03',
  mar: '03',
  april: '04',
  apr: '04',
  mei: '05',
  may: '05',
  juni: '06',
  jun: '06',
  juli: '07',
  jul: '07',
  agustus: '08',
  agt: '08',
  agu: '08',
  aug: '08',
  september: '09',
  sep: '09',
  oktober: '10',
  okt: '10',
  oct: '10',
  november: '11',
  nov: '11',
  desember: '12',
  des: '12',
  dec: '12',
};

const BULAN_INDO_NAMES = [
  'Januari',
  'Februari',
  'Maret',
  'April',
  'Mei',
  'Juni',
  'Juli',
  'Agustus',
  'September',
  'Oktober',
  'November',
  'Desember',
];

export function dateToPeriodeIndo(isoDate: string): string {
  const m = isoDate.match(/^(\d{4})-(\d{2})-\d{2}$/);
  if (!m) return '';
  const idx = parseInt(m[2], 10) - 1;
  if (idx < 0 || idx > 11) return '';
  return `${BULAN_INDO_NAMES[idx]} ${m[1]}`;
}

export function normalizeExcelDate(value: unknown, fallbackIso?: string): string {
  const fallback =
    fallbackIso ??
    (() => {
      const now = new Date();
      return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
    })();

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, '0')}-${String(value.getDate()).padStart(2, '0')}`;
  }

  if (typeof value === 'number' && Number.isFinite(value) && value > 20000 && value < 80000) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y && parsed.m && parsed.d) {
      return `${String(parsed.y).padStart(4, '0')}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`;
    }
  }

  const raw = String(value ?? '').trim();
  if (!raw) return fallback;

  // Numeric string representing Excel serial date
  if (/^\d{5}(\.\d+)?$/.test(raw)) {
    const serial = Number(raw);
    if (serial > 20000 && serial < 80000) {
      const parsed = XLSX.SSF.parse_date_code(serial);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        return `${String(parsed.y).padStart(4, '0')}-${String(parsed.m).padStart(2, '0')}-${String(parsed.d).padStart(2, '0')}`;
      }
    }
  }

  // YYYY-MM-DD or YYYY/MM/DD
  const ymd = raw.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (ymd) {
    const mm = parseInt(ymd[2], 10);
    const dd = parseInt(ymd[3], 10);
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${ymd[1]}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
    }
  }

  // DD/MM/YYYY or DD-MM-YYYY
  const dmy = raw.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (dmy) {
    const dd = parseInt(dmy[1], 10);
    const mm = parseInt(dmy[2], 10);
    const yyyy = dmy[3].length === 2 ? `20${dmy[3]}` : dmy[3];
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${yyyy}-${String(mm).padStart(2, '0')}-${String(dd).padStart(2, '0')}`;
    }
  }

  // e.g. "5 Januari 2025" or "05 Jan 2025"
  const indo = raw.toLowerCase().match(/^(\d{1,2})\s+([a-z]+)\s+(\d{4})/);
  if (indo) {
    const dd = parseInt(indo[1], 10);
    const mmStr = BULAN_INDO_MAP[indo[2]];
    if (mmStr && dd >= 1 && dd <= 31) {
      return `${indo[3]}-${mmStr}-${String(dd).padStart(2, '0')}`;
    }
  }

  return fallback;
}

export function autoDetectCashMapping(headers: string[]): Record<CashFieldKey, string> {
  const mapping = {} as Record<CashFieldKey, string>;
  const used = new Set<string>();

  const normalize = (s: string) =>
    s.toLowerCase().replace(/[^a-z0-9]/g, ' ').replace(/\s+/g, ' ').trim();

  // Exact match pass
  for (const field of CASH_TARGET_FIELDS) {
    mapping[field.key] = '';
    for (const h of headers) {
      if (used.has(h)) continue;
      const nh = normalize(h);
      if (field.aliases.includes(nh)) {
        mapping[field.key] = h;
        used.add(h);
        break;
      }
    }
  }

  // Substring fallback pass (skip 'jenis' matching 'jenis biaya' if already used)
  for (const field of CASH_TARGET_FIELDS) {
    if (mapping[field.key]) continue;
    for (const h of headers) {
      if (used.has(h)) continue;
      const nh = normalize(h);
      if (field.key === 'jenis' && nh.includes('biaya')) continue;
      if (field.aliases.some((alias) => alias.length >= 3 && nh.includes(alias))) {
        mapping[field.key] = h;
        used.add(h);
        break;
      }
    }
  }

  return mapping;
}

function findBestHeaderRow(matrix: unknown[][], kind: 'meter' | 'cash'): { row: number; score: number } {
  let bestRow = 0;
  let bestScore = -1;
  for (let i = 0; i < Math.min(8, matrix.length); i++) {
    const line = (matrix[i] ?? []).map((v) => String(v ?? '').toLowerCase().trim());
    let score = 0;
    if (kind === 'meter') {
      if (line.some((c) => c === 'no' || c.includes('nomor'))) score += 2;
      if (line.some((c) => c.includes('nama'))) score += 2;
      if (line.some((c) => c.includes('alamat'))) score += 1;
      if (line.some((c) => c.includes('awal') || c.includes('akhir'))) score += 2;
      if (line.some((c) => c.includes('pemakaian') || c.includes('pakai'))) score += 1;
      if (line.some((c) => c.includes('tagihan') || c.includes('tarif'))) score += 1;
    } else {
      if (line.some((c) => c.includes('tanggal') || c === 'tgl')) score += 2;
      if (line.some((c) => c.includes('uraian') || c.includes('keterangan') || c.includes('deskripsi'))) score += 3;
      if (line.some((c) => c === 'jml' || c === 'qty' || c.includes('kuantitas'))) score += 1;
      if (line.some((c) => c.includes('harga'))) score += 2;
      if (line.some((c) => c === 'total' || c.includes('nominal') || c === 'jumlah')) score += 2;
      if (line.some((c) => c.includes('jenis biaya') || c.includes('kategori'))) score += 2;
      if (line.some((c) => c === 'jenis')) score += 1;
    }
    if (score > bestScore) {
      bestScore = score;
      bestRow = i;
    }
  }
  return { row: bestRow, score: bestScore };
}

export function extractCashSheetRows(
  wb: XLSX.WorkBook,
  sheetName: string,
  headerIdx?: number
): {
  headerRowIndex: number;
  headers: string[];
  rawRows: Record<string, unknown>[];
  mapping: Record<CashFieldKey, string>;
} {
  const ws = wb.Sheets[sheetName];
  if (!ws) {
    return { headerRowIndex: 0, headers: [], rawRows: [], mapping: {} as Record<CashFieldKey, string> };
  }
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
  if (matrix.length === 0) {
    return { headerRowIndex: 0, headers: [], rawRows: [], mapping: {} as Record<CashFieldKey, string> };
  }

  const chosenIdx = headerIdx !== undefined ? headerIdx : findBestHeaderRow(matrix, 'cash').row;
  const safeHeaderRow = Math.min(chosenIdx, Math.max(0, matrix.length - 1));
  const headerCells = (matrix[safeHeaderRow] ?? []).map((cell, i) => {
    const text = String(cell ?? '').trim();
    return text || `Kolom ${i + 1}`;
  });

  const uniqueHeaders: string[] = [];
  const counts = new Map<string, number>();
  for (const h of headerCells) {
    const c = counts.get(h) ?? 0;
    counts.set(h, c + 1);
    uniqueHeaders.push(c === 0 ? h : `${h} (${c + 1})`);
  }

  const rows: Record<string, unknown>[] = [];
  for (let r = safeHeaderRow + 1; r < matrix.length; r++) {
    const arr = matrix[r] ?? [];
    const hasAny = arr.some((v) => String(v ?? '').trim() !== '');
    if (!hasAny) continue;
    const obj: Record<string, unknown> = {};
    uniqueHeaders.forEach((h, c) => {
      obj[h] = arr[c] ?? '';
    });
    rows.push(obj);
  }

  return {
    headerRowIndex: safeHeaderRow,
    headers: uniqueHeaders,
    rawRows: rows,
    mapping: autoDetectCashMapping(uniqueHeaders),
  };
}

export function mapCashRowsToInputs(
  rawRows: Record<string, unknown>[],
  mapping: Record<CashFieldKey, string>,
  defaultKind: CashKind,
  defaultPeriode: string
): CashTransactionInput[] {
  const results: CashTransactionInput[] = [];

  for (const row of rawRows) {
    const getStr = (k: CashFieldKey) => {
      const col = mapping[k];
      return col ? String(row[col] ?? '').trim() : '';
    };

    const keteranganRaw = getStr('keterangan');
    const kategoriRaw = getStr('kategori');
    const qtyParsed = mapping.qty ? parseLooseNumber(row[mapping.qty]) : null;
    const hargaParsed = mapping.hargaSatuan ? parseLooseNumber(row[mapping.hargaSatuan]) : null;
    const totalParsed = mapping.jumlah ? parseLooseNumber(row[mapping.jumlah]) : null;

    // Skip empty or summary footer rows
    if (!keteranganRaw && !kategoriRaw && totalParsed === null && hargaParsed === null) {
      continue;
    }
    if (/^(total|grand total|jumlah total|saldo|subtotal)$/i.test(keteranganRaw)) {
      continue;
    }

    const qty = qtyParsed !== null && qtyParsed > 0 ? clampAmount(qtyParsed) : 1;
    let jumlah = 0;
    let hargaSatuan = 0;

    if (totalParsed !== null && totalParsed > 0) {
      jumlah = clampAmount(Math.round(totalParsed));
      hargaSatuan =
        hargaParsed !== null && hargaParsed > 0
          ? clampAmount(Math.round(hargaParsed))
          : clampAmount(Math.round(jumlah / qty));
    } else if (hargaParsed !== null && hargaParsed > 0) {
      hargaSatuan = clampAmount(Math.round(hargaParsed));
      jumlah = clampAmount(Math.round(qty * hargaSatuan));
    } else {
      continue; // Cannot import a row without any nominal value
    }

    const rawJenis = getStr('jenis').toLowerCase();
    let jenis: CashKind = defaultKind;
    if (
      rawJenis.includes('masuk') ||
      rawJenis.includes('pemasukan') ||
      rawJenis.includes('income') ||
      rawJenis === 'in' ||
      rawJenis === 'd' ||
      rawJenis === 'debet'
    ) {
      jenis = 'pemasukan';
    } else if (
      rawJenis.includes('keluar') ||
      rawJenis.includes('pengeluaran') ||
      rawJenis.includes('expense') ||
      rawJenis === 'out' ||
      rawJenis === 'k' ||
      rawJenis === 'kredit'
    ) {
      jenis = 'pengeluaran';
    }

    const tanggal = normalizeExcelDate(mapping.tanggal ? row[mapping.tanggal] : '');
    const periodeRaw = getStr('periode');
    const periode = (
      periodeRaw ||
      dateToPeriodeIndo(tanggal) ||
      defaultPeriode.trim() ||
      'Januari 2025'
    ).slice(0, FIELD_LIMITS.periode);

    results.push({
      tanggal,
      jenis,
      kategori: (kategoriRaw || 'Lain-lain').slice(0, FIELD_LIMITS.cashKategori),
      keterangan: (keteranganRaw || kategoriRaw || '-').slice(0, FIELD_LIMITS.cashKeterangan),
      qty,
      hargaSatuan,
      jumlah,
      periode,
    });
  }

  return results;
}

export function detectReportWorkbookSheets(wb: XLSX.WorkBook): {
  meterSheet: string | null;
  meterHeaderRow: number;
  cashSheet: string | null;
  cashHeaderRow: number;
} {
  let meterSheet: string | null = null;
  let meterHeaderRow = 0;
  let meterBest = 0;

  let cashSheet: string | null = null;
  let cashHeaderRow = 0;
  let cashBest = 0;

  for (const name of wb.SheetNames) {
    const lower = name.toLowerCase();
    const ws = wb.Sheets[name];
    if (!ws) continue;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    if (matrix.length < 2) continue;

    // Skip obvious summary sheets when auto-selecting
    const isSummarySheet =
      lower === 'ringkasan' ||
      lower === 'per_bulan' ||
      lower === 'per_golongan' ||
      lower === 'per_alamat' ||
      lower === 'per_kategori';
    if (isSummarySheet) continue;

    const meterHit = findBestHeaderRow(matrix, 'meter');
    const cashHit = findBestHeaderRow(matrix, 'cash');

    const meterBonus =
      lower.includes('rincian') || lower.includes('data2025') || lower.includes('data') ? 4 : 0;
    const cashBonus =
      lower.includes('kas_manual') ||
      lower.includes('transaksi') ||
      lower.includes('kas') ||
      lower.includes('keuangan')
        ? 4
        : 0;

    if (meterHit.score + meterBonus >= 5 && meterHit.score + meterBonus > meterBest) {
      meterBest = meterHit.score + meterBonus;
      meterSheet = name;
      meterHeaderRow = meterHit.row;
    }

    if (cashHit.score + cashBonus >= 5 && cashHit.score + cashBonus > cashBest) {
      cashBest = cashHit.score + cashBonus;
      cashSheet = name;
      cashHeaderRow = cashHit.row;
    }
  }

  // If the same sheet matched both, assign it to the stronger signal
  if (meterSheet && cashSheet && meterSheet === cashSheet) {
    if (cashBest >= meterBest) meterSheet = null;
    else cashSheet = null;
  }

  return { meterSheet, meterHeaderRow, cashSheet, cashHeaderRow };
}
