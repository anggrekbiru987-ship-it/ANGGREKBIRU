import type { WaterMeterRecord } from '../types';
import { comparePeriodeAsc, sortByNo } from './terbilang';

export interface UnpaidPeriodItem {
  id: string;
  periode: string;
  tagihan: number;
  isManualSaldo?: boolean;
}

export interface CustomerArrearsSummary {
  customerKey: string;
  no: string;
  nama: string;
  alamat: string;
  gol: string;
  unpaidCount: number;
  manualSaldo: number;
  totalArrears: number;
  items: UnpaidPeriodItem[];
  latestRecordId: string;
  latestPeriode: string;
}

export function normalizeCustomerKey(no: string): string {
  return no.trim().toLowerCase();
}

export interface PriorArrearsInfo {
  unpaidPriorRecords: WaterMeterRecord[];
  monthCount: number;
  amount: number;
  isManualOnly: boolean;
}

const EMPTY_PRIOR_ARREARS: PriorArrearsInfo = {
  unpaidPriorRecords: [],
  monthCount: 0,
  amount: 0,
  isManualOnly: false,
};

/**
 * Menghitung peta tunggakan sebelum periode tertentu untuk SELURUH record sekaligus dalam satu pass per pelanggan (O(N)).
 * Menghindari pemindaian ulang O(N²) pada tabel DATA2025, rincian golongan, dan cetak struk.
 */
export function buildPriorArrearsMap(
  allRecords: WaterMeterRecord[],
  includePriorRows: boolean
): Map<string, PriorArrearsInfo> {
  const result = new Map<string, PriorArrearsInfo>();
  const byCustomer = new Map<string, WaterMeterRecord[]>();

  for (let i = 0; i < allRecords.length; i++) {
    const rec = allRecords[i];
    const key = normalizeCustomerKey(rec.no);
    let list = byCustomer.get(key);
    if (!list) {
      list = [];
      byCustomer.set(key, list);
    }
    list.push(rec);
  }

  for (const list of byCustomer.values()) {
    // Urutkan record milik pelanggan ini secara kronologis sekali saja
    if (list.length > 1) {
      list.sort((a, b) => comparePeriodeAsc(a.periode, b.periode));
    }

    for (let i = 0; i < list.length; i++) {
      const record = list[i];
      const unpaidPriorRecords: WaterMeterRecord[] = [];
      let priorUnpaidSum = 0;

      for (let j = 0; j < list.length; j++) {
        if (j === i) continue;
        const other = list[j];
        if (
          other.statusBayar !== 'lunas' &&
          other.tagihan > 0 &&
          comparePeriodeAsc(other.periode, record.periode) < 0
        ) {
          unpaidPriorRecords.push(other);
          priorUnpaidSum += other.tagihan;
        }
      }

      const manualTunggakan = Math.round(record.tunggakan ?? 0);
      const roundedPriorSum = Math.round(priorUnpaidSum);

      if (includePriorRows && unpaidPriorRecords.length > 0) {
        result.set(record.id, {
          unpaidPriorRecords,
          monthCount: unpaidPriorRecords.length,
          amount: manualTunggakan > 0 ? manualTunggakan : roundedPriorSum,
          isManualOnly: false,
        });
      } else if (manualTunggakan > 0) {
        result.set(record.id, {
          unpaidPriorRecords: [],
          monthCount: 1,
          amount: manualTunggakan,
          isManualOnly: true,
        });
      } else {
        result.set(record.id, EMPTY_PRIOR_ARREARS);
      }
    }
  }

  return result;
}

/**
 * Menghitung tunggakan sebelum periode tertentu untuk satu pelanggan (dipakai di Struk & Tabel).
 * Tidak melakukan hitung ganda antara field manual `record.tunggakan` dan riwayat bulan sebelumnya yang belum lunas.
 */
export function computePriorArrearsForRecord(
  record: WaterMeterRecord,
  allRecords: WaterMeterRecord[],
  includePriorRows: boolean
): PriorArrearsInfo {
  const key = normalizeCustomerKey(record.no);
  const unpaidPriorRecords = allRecords
    .filter(
      (other) =>
        other.id !== record.id &&
        normalizeCustomerKey(other.no) === key &&
        other.statusBayar !== 'lunas' &&
        other.tagihan > 0 &&
        comparePeriodeAsc(other.periode, record.periode) < 0
    )
    .sort((a, b) => comparePeriodeAsc(a.periode, b.periode));

  const manualTunggakan = Math.round(record.tunggakan ?? 0);
  const priorUnpaidSum = Math.round(
    unpaidPriorRecords.reduce((sum, r) => sum + (r.tagihan ?? 0), 0)
  );

  if (includePriorRows && unpaidPriorRecords.length > 0) {
    const amount = manualTunggakan > 0 ? manualTunggakan : priorUnpaidSum;
    return {
      unpaidPriorRecords,
      monthCount: unpaidPriorRecords.length,
      amount,
      isManualOnly: false,
    };
  }

  if (manualTunggakan > 0) {
    return {
      unpaidPriorRecords: [],
      monthCount: 1,
      amount: manualTunggakan,
      isManualOnly: true,
    };
  }

  return EMPTY_PRIOR_ARREARS;
}

/**
 * Menghitung rekap total tunggakan (berapa bulan & besarannya) untuk seluruh pelanggan di DATA2025.
 */
export function computeAllCustomerArrears(records: WaterMeterRecord[]): CustomerArrearsSummary[] {
  const grouped = new Map<string, WaterMeterRecord[]>();
  for (const rec of records) {
    const key = normalizeCustomerKey(rec.no);
    const list = grouped.get(key);
    if (list) list.push(rec);
    else grouped.set(key, [rec]);
  }

  const summaries: CustomerArrearsSummary[] = [];

  for (const [key, customerRecords] of grouped.entries()) {
    const sorted = [...customerRecords].sort((a, b) => comparePeriodeAsc(a.periode, b.periode));
    const latest = sorted[sorted.length - 1];

    const unpaidRows = sorted.filter((r) => r.statusBayar !== 'lunas' && r.tagihan > 0);
    const unpaidRowsSum = Math.round(unpaidRows.reduce((acc, r) => acc + r.tagihan, 0));

    // Saldo tunggakan manual pada catatan terbaru (untuk kasus impor Excel 1 bulan saja)
    const latestManual = Math.round(latest.tunggakan ?? 0);

    // Hindari hitung ganda: jika catatan terbaru memiliki tunggakan manual > 0 dan belum ada riwayat
    // bulan sebelumnya yang belum lunas, atau nilainya lebih besar dari riwayat sebelumnya, catat selisihnya.
    const priorUnpaidRows = unpaidRows.filter((r) => r.id !== latest.id);
    const priorUnpaidSum = Math.round(priorUnpaidRows.reduce((acc, r) => acc + r.tagihan, 0));
    const extraManualSaldo =
      latestManual > priorUnpaidSum ? latestManual - priorUnpaidSum : 0;

    const items: UnpaidPeriodItem[] = unpaidRows.map((r) => ({
      id: r.id,
      periode: r.periode,
      tagihan: Math.round(r.tagihan),
    }));

    if (extraManualSaldo > 0) {
      items.unshift({
        id: `${latest.id}_saldo`,
        periode: 'Tunggakan Sebelumnya',
        tagihan: extraManualSaldo,
        isManualSaldo: true,
      });
    }

    const totalArrears = unpaidRowsSum + extraManualSaldo;
    if (totalArrears <= 0) continue;

    // Jika hanya ada saldo manual (tanpa baris bulan belum lunas), tetap hitung 1 bulan agar informatif.
    const unpaidCount = unpaidRows.length + (extraManualSaldo > 0 ? 1 : 0);

    summaries.push({
      customerKey: key,
      no: latest.no,
      nama: latest.nama,
      alamat: latest.alamat,
      gol: latest.gol,
      unpaidCount,
      manualSaldo: extraManualSaldo,
      totalArrears,
      items,
      latestRecordId: latest.id,
      latestPeriode: latest.periode,
    });
  }

  return summaries.sort((a, b) => {
    if (b.unpaidCount !== a.unpaidCount) return b.unpaidCount - a.unpaidCount;
    if (b.totalArrears !== a.totalArrears) return b.totalArrears - a.totalArrears;
    return sortByNo(a, b);
  });
}
