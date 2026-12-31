import { FIELD_LIMITS } from '../types';

const SATUAN = [
  '',
  'Satu',
  'Dua',
  'Tiga',
  'Empat',
  'Lima',
  'Enam',
  'Tujuh',
  'Delapan',
  'Sembilan',
  'Sepuluh',
  'Sebelas',
];

function terbilangCore(n: number): string {
  const num = Math.floor(Math.abs(n));
  if (num < 12) return SATUAN[num];
  if (num < 20) return `${terbilangCore(num - 10)} Belas`;
  if (num < 100) {
    const puluh = Math.floor(num / 10);
    const sisa = num % 10;
    return `${SATUAN[puluh]} Puluh${sisa > 0 ? ` ${terbilangCore(sisa)}` : ''}`;
  }
  if (num < 200) {
    const sisa = num - 100;
    return `Seratus${sisa > 0 ? ` ${terbilangCore(sisa)}` : ''}`;
  }
  if (num < 1000) {
    const ratus = Math.floor(num / 100);
    const sisa = num % 100;
    return `${SATUAN[ratus]} Ratus${sisa > 0 ? ` ${terbilangCore(sisa)}` : ''}`;
  }
  if (num < 2000) {
    const sisa = num - 1000;
    return `Seribu${sisa > 0 ? ` ${terbilangCore(sisa)}` : ''}`;
  }
  if (num < 1000000) {
    const ribu = Math.floor(num / 1000);
    const sisa = num % 1000;
    return `${terbilangCore(ribu)} Ribu${sisa > 0 ? ` ${terbilangCore(sisa)}` : ''}`;
  }
  if (num < 1000000000) {
    const juta = Math.floor(num / 1000000);
    const sisa = num % 1000000;
    return `${terbilangCore(juta)} Juta${sisa > 0 ? ` ${terbilangCore(sisa)}` : ''}`;
  }
  if (num < 1000000000000) {
    const miliar = Math.floor(num / 1000000000);
    const sisa = num % 1000000000;
    return `${terbilangCore(miliar)} Miliar${sisa > 0 ? ` ${terbilangCore(sisa)}` : ''}`;
  }
  return String(num);
}

export function terbilangRupiah(nilai: number): string {
  const rounded = Math.round(nilai);
  if (!Number.isFinite(rounded) || rounded <= 0) {
    return 'Nol Rupiah';
  }
  const hasil = `${terbilangCore(rounded).replace(/\s+/g, ' ').trim()} Rupiah`;
  return hasil.slice(0, FIELD_LIMITS.terbilang);
}

const RUPIAH_FORMATTER = new Intl.NumberFormat('id-ID', {
  maximumFractionDigits: 0,
});

const ANGKA_FORMATTER = new Intl.NumberFormat('id-ID', {
  maximumFractionDigits: 2,
});

export function formatRupiah(nilai: number | null | undefined): string {
  if (nilai === null || nilai === undefined || !Number.isFinite(nilai)) return 'Rp 0';
  return `Rp ${RUPIAH_FORMATTER.format(Math.round(nilai))}`;
}

export function formatAngka(nilai: number | null | undefined): string {
  if (nilai === null || nilai === undefined || !Number.isFinite(nilai)) return '-';
  return ANGKA_FORMATTER.format(nilai);
}

export function clampAmount(raw: unknown): number {
  const num = typeof raw === 'number' ? raw : parseLooseNumber(raw);
  if (num === null || !Number.isFinite(num) || num < 0) return 0;
  return Math.min(FIELD_LIMITS.maxAmount, Math.round(num * 100) / 100);
}

export function parseLooseNumber(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number') {
    return Number.isFinite(raw) ? raw : null;
  }
  const str = String(raw).trim();
  if (!str || str === '-' || str === '—') return null;

  // Hilangkan "Rp", spasi, dll.
  let cleaned = str.replace(/rp/gi, '').replace(/\s+/g, '').replace(/[^0-9.,-]/g, '');
  if (!cleaned) return null;

  const hasComma = cleaned.includes(',');
  const hasDot = cleaned.includes('.');

  if (hasComma && hasDot) {
    // Format ID: 1.250.000,50 -> titik ribuan, koma desimal
    if (cleaned.lastIndexOf(',') > cleaned.lastIndexOf('.')) {
      cleaned = cleaned.replace(/\./g, '').replace(',', '.');
    } else {
      // Format EN: 1,250,000.50 -> koma ribuan, titik desimal
      cleaned = cleaned.replace(/,/g, '');
    }
  } else if (hasComma && !hasDot) {
    const parts = cleaned.split(',');
    // Jika satu koma dan 1-2 digit belakang, kemungkinan desimal
    if (parts.length === 2 && parts[1].length <= 2) {
      cleaned = cleaned.replace(',', '.');
    } else {
      cleaned = cleaned.replace(/,/g, '');
    }
  } else if (hasDot && !hasComma) {
    const parts = cleaned.split('.');
    // Format ribuan Indonesia: 12.500 atau 1.250.000
    if (parts.length > 2 || (parts.length === 2 && parts[1].length === 3)) {
      cleaned = cleaned.replace(/\./g, '');
    }
  }

  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : null;
}

export function hitungTagihan(params: {
  meterAwal: number;
  meterAkhir: number | null;
  tarif: number;
  lampu: number;
  admin: number;
  tunggakan?: number;
}): {
  pemakaian: number;
  biayaAir: number;
  tagihan: number;
  tunggakan: number;
  totalBayar: number;
  terbilang: string;
} {
  const awal = clampAmount(params.meterAwal);
  const tarif = clampAmount(params.tarif);
  const lampu = clampAmount(params.lampu);
  const admin = clampAmount(params.admin);
  const tunggakan = clampAmount(params.tunggakan ?? 0);

  if (params.meterAkhir === null || !Number.isFinite(params.meterAkhir)) {
    return {
      pemakaian: 0,
      biayaAir: 0,
      tagihan: 0,
      tunggakan,
      totalBayar: tunggakan,
      terbilang: tunggakan > 0 ? terbilangRupiah(tunggakan) : '',
    };
  }

  const akhir = clampAmount(params.meterAkhir);
  const pemakaian = Math.max(0, Math.round((akhir - awal) * 100) / 100);
  const biayaAir = Math.round(pemakaian * tarif);
  const tagihan = Math.min(FIELD_LIMITS.maxAmount, Math.round(biayaAir + lampu + admin));
  const totalBayar = Math.min(FIELD_LIMITS.maxAmount, Math.round(tagihan + tunggakan));
  const terbilang = totalBayar > 0 ? terbilangRupiah(totalBayar) : 'Nol Rupiah';

  return { pemakaian, biayaAir, tagihan, tunggakan, totalBayar, terbilang };
}

const BULAN_ID = [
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

const PERIODE_REGEXES = BULAN_ID.map((bulan, idx) => {
  const nama = bulan.toLowerCase();
  const short = nama.slice(0, 3);
  return {
    month: idx + 1,
    regex: new RegExp(`^(${nama}|${short})[\\s\\-/]*(\\d{4})$`, 'i'),
  };
});

const ISO_PERIODE_REGEX = /^(\d{4})-(\d{1,2})$/;
const PERIODE_ORDER_CACHE = new Map<string, number>();

/**
 * Mengubah label periode (mis. "Januari 2025" atau "2025-01") menjadi angka urut YYYYMM untuk sorting kronologis.
 */
export function parsePeriodeOrder(periode: string): number {
  const cached = PERIODE_ORDER_CACHE.get(periode);
  if (cached !== undefined) return cached;

  const trimmed = periode.trim();
  let result = 0;

  for (let i = 0; i < PERIODE_REGEXES.length; i++) {
    const match = trimmed.match(PERIODE_REGEXES[i].regex);
    if (match) {
      result = parseInt(match[2], 10) * 100 + PERIODE_REGEXES[i].month;
      break;
    }
  }

  if (result === 0) {
    const isoMatch = trimmed.match(ISO_PERIODE_REGEX);
    if (isoMatch) {
      result = parseInt(isoMatch[1], 10) * 100 + parseInt(isoMatch[2], 10);
    }
  }

  if (PERIODE_ORDER_CACHE.size < 2000) {
    PERIODE_ORDER_CACHE.set(periode, result);
  }
  return result;
}

export function comparePeriodeAsc(a: string, b: string): number {
  if (a === b) return 0;
  const oa = parsePeriodeOrder(a);
  const ob = parsePeriodeOrder(b);
  if (oa > 0 && ob > 0 && oa !== ob) return oa - ob;
  return a.localeCompare(b, 'id');
}

export function suggestNextPeriod(currentPeriod: string): string {
  const trimmed = currentPeriod.trim();
  if (!trimmed) return 'Februari 2025';

  for (let i = 0; i < PERIODE_REGEXES.length; i++) {
    const match = trimmed.match(PERIODE_REGEXES[i].regex);
    if (match) {
      const year = parseInt(match[2], 10);
      const nextIdx = (i + 1) % 12;
      const nextYear = i === 11 ? year + 1 : year;
      return `${BULAN_ID[nextIdx]} ${nextYear}`;
    }
  }

  const isoMatch = trimmed.match(ISO_PERIODE_REGEX);
  if (isoMatch) {
    const year = parseInt(isoMatch[1], 10);
    const month = parseInt(isoMatch[2], 10);
    if (month >= 1 && month <= 12) {
      const nextMonth = month === 12 ? 1 : month + 1;
      const nextYear = month === 12 ? year + 1 : year;
      return `${nextYear}-${String(nextMonth).padStart(2, '0')}`;
    }
  }

  return `${trimmed} (Berikutnya)`;
}

const NO_COLLATOR = new Intl.Collator('id', { numeric: true, sensitivity: 'base' });

export function sortByNo(a: { no: string }, b: { no: string }): number {
  return NO_COLLATOR.compare(a.no, b.no);
}

export function generateSafeDocId(prefix: string): string {
  const rand = Math.random().toString(36).slice(2, 10);
  const ts = Date.now().toString(36);
  return `${prefix}_${ts}_${rand}`.replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 64);
}
