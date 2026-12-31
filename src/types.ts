import type { Timestamp } from 'firebase/firestore';

export const COLLECTION_DATA2025 = 'DATA2025';
export const COLLECTION_SETTINGS = 'pengaturan';
export const COLLECTION_CASH = 'keuangan';

/**
 * Batas panjang field sinkron dengan firebase-blueprint.json & firestore.rules.
 */
export const FIELD_LIMITS = {
  ownerId: 128,
  no: 32,
  nama: 120,
  alamat: 240,
  gol: 32,
  terbilang: 300,
  periode: 40,
  maxAmount: 999999999,
  namaInstansi: 120,
  alamatKantor: 240,
  telepon: 40,
  kota: 80,
  namaPetugas: 100,
  catatanStruk: 280,
  catatanStruk2: 280,
  maxTarifItems: 20,
  cashKategori: 60,
  cashKeterangan: 240,
} as const;

export const ID_PATTERN = /^[a-zA-Z0-9_-]+$/;

export type StatusBayar = 'belum' | 'lunas';

export interface WaterMeterRecord {
  id: string;
  ownerId: string;
  no: string;
  nama: string;
  alamat: string;
  meterAwal: number;
  meterAkhir: number | null;
  pemakaian: number;
  gol: string;
  tarif: number;
  lampu: number;
  admin: number;
  tagihan: number;
  tunggakan: number;
  statusBayar: StatusBayar;
  terbilang: string;
  periode: string;
  createdAt?: Timestamp | null;
  updatedAt?: Timestamp | null;
}

export interface WaterMeterInput {
  no: string;
  nama: string;
  alamat: string;
  meterAwal: number;
  meterAkhir: number | null;
  pemakaian?: number;
  gol: string;
  tarif: number;
  lampu: number;
  admin: number;
  tagihan?: number;
  tunggakan?: number;
  statusBayar?: StatusBayar;
  terbilang?: string;
  periode: string;
}

export interface TarifGolonganItem {
  gol: string;
  label: string;
  tarif: number;
}

export interface UtilitySettings {
  ownerId: string;
  namaInstansi: string;
  alamatKantor: string;
  telepon: string;
  kota: string;
  namaPetugas: string;
  catatanStruk: string;
  catatanStruk2: string;
  periodeAktif: string;
  tarifGolongan: TarifGolonganItem[];
  defaultLampu: number;
  defaultAdmin: number;
  updatedAt?: Timestamp | null;
}

export const DEFAULT_TARIF_GOLONGAN: TarifGolonganItem[] = [
  { gol: 'R1', label: 'Rumah Tangga 1', tarif: 2500 },
  { gol: 'R2', label: 'Rumah Tangga 2', tarif: 3000 },
  { gol: 'S1', label: 'Sosial / Masjid / Mushola', tarif: 1500 },
  { gol: 'N1', label: 'Niaga / Usaha Kecil', tarif: 4000 },
];

export const DEFAULT_SETTINGS_BASE: Omit<UtilitySettings, 'ownerId' | 'updatedAt'> = {
  namaInstansi: 'Pengelola Air Bersih Tirta Lestari',
  alamatKantor: 'Jl. Balai Desa No. 01, RT 01 / RW 01',
  telepon: '0812-3456-7890',
  kota: 'Desa Makmur',
  namaPetugas: 'Yasmiko',
  catatanStruk: 'Mohon lakukan pembayaran paling lambat tanggal 20 setiap bulan. Simpan struk ini sebagai bukti sah pembayaran.',
  catatanStruk2: '',
  periodeAktif: 'Januari 2025',
  tarifGolongan: DEFAULT_TARIF_GOLONGAN,
  defaultLampu: 5000,
  defaultAdmin: 3000,
};

export type ActiveTab = 'data' | 'import' | 'kontrol' | 'tunggakan' | 'laporan' | 'struk' | 'pengaturan';

export type ReceiptLayout = '6x19' | 'a4-2' | 'a4-4' | 'thermal-80' | 'thermal-58';

export type CashKind = 'pemasukan' | 'pengeluaran';

export interface CashTransaction {
  id: string;
  ownerId: string;
  tanggal: string; // YYYY-MM-DD
  jenis: CashKind;
  kategori: string;
  keterangan: string;
  qty?: number;
  hargaSatuan?: number;
  jumlah: number;
  periode: string;
  createdAt?: Timestamp | null;
  updatedAt?: Timestamp | null;
}

export interface CashTransactionInput {
  tanggal: string;
  jenis: CashKind;
  kategori: string;
  keterangan: string;
  qty?: number;
  hargaSatuan?: number;
  jumlah: number;
  periode: string;
}

export const CASH_CATEGORIES: Record<CashKind, string[]> = {
  pemasukan: [
    'Iuran Air',
    'Pemasangan Baru',
    'Tunggakan Lama',
    'Denda',
    'Bantuan / Hibah',
    'Lain-lain',
  ],
  pengeluaran: [
    'Listrik / Pompa',
    'Perbaikan Pipa & Alat',
    'Honor Petugas',
    'Iuran Lampu',
    'ATK & Operasional',
    'Lain-lain',
  ],
};
