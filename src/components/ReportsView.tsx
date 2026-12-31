import { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Printer,
  Download,
  Upload,
  CalendarDays,
  CalendarRange,
  Droplets,
  Users,
  Wallet,
  CheckCircle2,
  ArrowLeftRight,
  Pencil,
  Trash2,
  Plus,
} from 'lucide-react';
import type {
  CashTransaction,
  CashTransactionInput,
  UtilitySettings,
  WaterMeterInput,
  WaterMeterRecord,
} from '../types';
import {
  comparePeriodeAsc,
  formatAngka,
  formatRupiah,
  parsePeriodeOrder,
  sortByNo,
} from '../utils/terbilang';
import { CashBookView, CashTransactionModal } from './CashBookView';
import { ReportExcelUploadModal } from './ReportExcelUploadModal';

interface ReportsViewProps {
  records: WaterMeterRecord[];
  periods: string[];
  settings: UtilitySettings;
  cashTransactions: CashTransaction[];
  onCreateCash: (input: CashTransactionInput) => Promise<void>;
  onUpdateCash: (id: string, input: CashTransactionInput) => Promise<void>;
  onDeleteCash: (id: string) => Promise<void>;
  onBatchCreateCash?: (
    inputs: CashTransactionInput[],
    onProgress: (done: number, total: number) => void
  ) => Promise<number>;
  onImportMeterExcel?: (
    inputs: WaterMeterInput[],
    options: {
      mode: 'append' | 'replace_period';
      autoCalculate: boolean;
      onProgress: (done: number, total: number) => void;
    }
  ) => Promise<number>;
}

type ReportMode = 'bulanan' | 'tahunan' | 'kas';

interface AggRow {
  key: string;
  label: string;
  count: number;
  recordedCount: number;
  paidCount: number;
  unpaidCount: number;
  pemakaian: number;
  biayaAir: number;
  lampu: number;
  admin: number;
  tagihan: number;
  tunggakan: number;
  paidAmount: number;
  unpaidAmount: number;
}

const BULAN_LIST = [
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

function extractYear(periode: string): string {
  const order = parsePeriodeOrder(periode);
  if (order > 0) return String(Math.floor(order / 100));
  const match = periode.match(/\b(19\d{2}|20\d{2})\b/);
  return match ? match[1] : 'Tanpa Tahun';
}

function extractMonthNumber(periode: string): number {
  const order = parsePeriodeOrder(periode);
  if (order > 0) return order % 100;
  const lower = periode.trim().toLowerCase();
  for (let i = 0; i < BULAN_LIST.length; i++) {
    const full = BULAN_LIST[i].toLowerCase();
    const short = full.slice(0, 3);
    if (lower.includes(full) || new RegExp(`\\b${short}\\b`, 'i').test(lower)) {
      return i + 1;
    }
  }
  return 0;
}

function extractCashMonthNumber(tanggal: string, periode: string): number {
  const m = tanggal.match(/^\d{4}-(\d{2})-\d{2}$/);
  if (m) return parseInt(m[1], 10);
  return extractMonthNumber(periode);
}

function shortPeriodeLabel(periode: string): string {
  const trimmed = periode.trim();
  const parts = trimmed.split(/[\s\-/]+/);
  if (parts.length >= 2) {
    const first = parts[0];
    if (/^\d{4}$/.test(first)) {
      const m = parseInt(parts[1], 10);
      const shortMonths = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agt', 'Sep', 'Okt', 'Nov', 'Des'];
      if (m >= 1 && m <= 12) return shortMonths[m - 1];
    }
    return first.slice(0, 3);
  }
  return trimmed.slice(0, 6);
}

function emptyAgg(key: string, label: string): AggRow {
  return {
    key,
    label,
    count: 0,
    recordedCount: 0,
    paidCount: 0,
    unpaidCount: 0,
    pemakaian: 0,
    biayaAir: 0,
    lampu: 0,
    admin: 0,
    tagihan: 0,
    tunggakan: 0,
    paidAmount: 0,
    unpaidAmount: 0,
  };
}

function addRecordToAgg(row: AggRow, rec: WaterMeterRecord): void {
  const pemakaian = Number(rec.pemakaian ?? 0);
  const biayaAir = Math.round(pemakaian * Number(rec.tarif ?? 0));
  const lampu = Math.round(Number(rec.lampu ?? 0));
  const admin = Math.round(Number(rec.admin ?? 0));
  const tagihan = Math.round(Number(rec.tagihan ?? 0));
  const tunggakan = Math.round(Number(rec.tunggakan ?? 0));

  row.count += 1;
  if (rec.meterAkhir !== null) row.recordedCount += 1;
  row.pemakaian = Math.round((row.pemakaian + pemakaian) * 100) / 100;
  row.biayaAir += biayaAir;
  row.lampu += lampu;
  row.admin += admin;
  row.tagihan += tagihan;
  row.tunggakan += tunggakan;

  if (rec.statusBayar === 'lunas') {
    row.paidCount += 1;
    row.paidAmount += tagihan;
  } else {
    row.unpaidCount += 1;
    row.unpaidAmount += tagihan;
  }
}

function sumAgg(rows: AggRow[], label = 'TOTAL'): AggRow {
  const total = emptyAgg('__total__', label);
  for (const r of rows) {
    total.count += r.count;
    total.recordedCount += r.recordedCount;
    total.paidCount += r.paidCount;
    total.unpaidCount += r.unpaidCount;
    total.pemakaian = Math.round((total.pemakaian + r.pemakaian) * 100) / 100;
    total.biayaAir += r.biayaAir;
    total.lampu += r.lampu;
    total.admin += r.admin;
    total.tagihan += r.tagihan;
    total.tunggakan += r.tunggakan;
    total.paidAmount += r.paidAmount;
    total.unpaidAmount += r.unpaidAmount;
  }
  return total;
}

function formatPercent(part: number, total: number): string {
  if (total <= 0) return '0%';
  return `${Math.round((part / total) * 100)}%`;
}

function groupRecords(
  items: WaterMeterRecord[],
  keyFn: (r: WaterMeterRecord) => { key: string; label: string },
  sortFn: (a: AggRow, b: AggRow) => number
): AggRow[] {
  const map = new Map<string, AggRow>();
  for (const rec of items) {
    const { key, label } = keyFn(rec);
    let agg = map.get(key);
    if (!agg) {
      agg = emptyAgg(key, label);
      map.set(key, agg);
    }
    addRecordToAgg(agg, rec);
  }
  return Array.from(map.values()).sort(sortFn);
}

export function ReportsView({
  records,
  periods,
  settings,
  cashTransactions,
  onCreateCash,
  onUpdateCash,
  onDeleteCash,
  onBatchCreateCash,
  onImportMeterExcel,
}: ReportsViewProps) {
  const [mode, setMode] = useState<ReportMode>('bulanan');
  const [selectedPeriode, setSelectedPeriode] = useState<string>(periods[0] ?? settings.periodeAktif);
  const [selectedYear, setSelectedYear] = useState<string>('');
  const [filterMonth, setFilterMonth] = useState<string>('ALL');
  const [filterAlamat, setFilterAlamat] = useState<string>('ALL');
  const [filterGol, setFilterGol] = useState<string>('ALL');
  const [showDetailRows, setShowDetailRows] = useState<boolean>(false);
  const [cashModalOpen, setCashModalOpen] = useState<boolean>(false);
  const [editingCashTx, setEditingCashTx] = useState<CashTransaction | null>(null);
  const [deleteCashTarget, setDeleteCashTarget] = useState<CashTransaction | null>(null);
  const [deletingCash, setDeletingCash] = useState<boolean>(false);
  const [uploadModalOpen, setUploadModalOpen] = useState<boolean>(false);

  const allPeriods = useMemo(() => {
    const set = new Set<string>();
    for (const p of periods) if (p) set.add(p);
    for (const tx of cashTransactions) if (tx.periode) set.add(tx.periode);
    return Array.from(set).sort((a, b) => comparePeriodeAsc(b, a));
  }, [periods, cashTransactions]);

  const years = useMemo(() => {
    const set = new Set<string>();
    for (const r of records) {
      set.add(extractYear(r.periode));
    }
    for (const tx of cashTransactions) {
      if (/^\d{4}-/.test(tx.tanggal)) set.add(tx.tanggal.slice(0, 4));
      else set.add(extractYear(tx.periode));
    }
    return Array.from(set).sort((a, b) => {
      if (a === 'Tanpa Tahun') return 1;
      if (b === 'Tanpa Tahun') return -1;
      return b.localeCompare(a, 'id', { numeric: true });
    });
  }, [records, cashTransactions]);

  useEffect(() => {
    if (
      allPeriods.length > 0 &&
      selectedPeriode !== 'ALL' &&
      !allPeriods.includes(selectedPeriode)
    ) {
      setSelectedPeriode(allPeriods[0]);
    }
  }, [allPeriods, selectedPeriode]);

  useEffect(() => {
    if (years.length > 0 && (!selectedYear || !years.includes(selectedYear))) {
      setSelectedYear(years[0]);
    }
  }, [years, selectedYear]);

  const availableMonthsInYear = useMemo(() => {
    const counts = new Map<number, number>();
    for (const r of records) {
      if (selectedYear && extractYear(r.periode) !== selectedYear) continue;
      const m = extractMonthNumber(r.periode);
      if (m >= 1 && m <= 12) counts.set(m, (counts.get(m) ?? 0) + 1);
    }
    for (const tx of cashTransactions) {
      const txYear = /^\d{4}-/.test(tx.tanggal) ? tx.tanggal.slice(0, 4) : extractYear(tx.periode);
      if (selectedYear && txYear !== selectedYear) continue;
      const m = extractCashMonthNumber(tx.tanggal, tx.periode);
      if (m >= 1 && m <= 12 && !counts.has(m)) counts.set(m, 0);
    }
    return counts;
  }, [records, cashTransactions, selectedYear]);

  const baseRecords = useMemo(() => {
    if (mode === 'bulanan') {
      if (selectedPeriode === 'ALL') return records;
      return records.filter((r) => r.periode === selectedPeriode);
    }
    return records.filter((r) => {
      if (selectedYear && extractYear(r.periode) !== selectedYear) return false;
      if (filterMonth !== 'ALL') {
        return extractMonthNumber(r.periode) === parseInt(filterMonth, 10);
      }
      return true;
    });
  }, [records, mode, selectedPeriode, selectedYear, filterMonth]);

  const { alamatOptions, golOptions, hasEmptyAlamat } = useMemo(() => {
    const addrSet = new Map<string, number>();
    const golSet = new Set<string>();
    let emptyAddr = 0;
    for (const r of baseRecords) {
      const addr = (r.alamat ?? '').trim();
      if (!addr) emptyAddr += 1;
      else addrSet.set(addr, (addrSet.get(addr) ?? 0) + 1);
      if (r.gol) golSet.add(r.gol);
    }
    return {
      alamatOptions: Array.from(addrSet.entries()).sort((a, b) =>
        a[0].localeCompare(b[0], 'id', { numeric: true })
      ),
      golOptions: Array.from(golSet).sort((a, b) =>
        a.localeCompare(b, 'id', { numeric: true })
      ),
      hasEmptyAlamat: emptyAddr,
    };
  }, [baseRecords]);

  useEffect(() => {
    if (
      filterAlamat !== 'ALL' &&
      filterAlamat !== '__EMPTY__' &&
      !alamatOptions.some(([a]) => a === filterAlamat)
    ) {
      setFilterAlamat('ALL');
    }
  }, [alamatOptions, filterAlamat]);

  useEffect(() => {
    if (filterGol !== 'ALL' && !golOptions.includes(filterGol)) {
      setFilterGol('ALL');
    }
  }, [golOptions, filterGol]);

  const filteredRecords = useMemo(() => {
    return baseRecords
      .filter((r) => {
        if (filterAlamat !== 'ALL') {
          const addr = (r.alamat ?? '').trim();
          if (filterAlamat === '__EMPTY__' && addr !== '') return false;
          if (filterAlamat !== '__EMPTY__' && addr !== filterAlamat) return false;
        }
        if (filterGol !== 'ALL' && r.gol !== filterGol) return false;
        return true;
      })
      .sort((a, b) => {
        const cmp = comparePeriodeAsc(a.periode, b.periode);
        if (cmp !== 0) return cmp;
        return sortByNo(a, b);
      });
  }, [baseRecords, filterAlamat, filterGol]);

  const summary = useMemo(() => {
    const agg = emptyAgg('__summary__', 'Ringkasan');
    const uniqueCustomers = new Set<string>();
    for (const rec of filteredRecords) {
      addRecordToAgg(agg, rec);
      uniqueCustomers.add(rec.no.trim().toLowerCase());
    }
    const avgPemakaian = agg.count > 0 ? Math.round((agg.pemakaian / agg.count) * 100) / 100 : 0;
    const paidPct = agg.tagihan > 0 ? Math.round((agg.paidAmount / agg.tagihan) * 100) : 0;
    return {
      ...agg,
      uniqueCustomers: uniqueCustomers.size,
      avgPemakaian,
      paidPct,
    };
  }, [filteredRecords]);

  const byMonth = useMemo(() => {
    if (mode !== 'tahunan') return [];
    return groupRecords(
      filteredRecords,
      (r) => ({ key: r.periode, label: r.periode }),
      (a, b) => comparePeriodeAsc(a.label, b.label)
    );
  }, [filteredRecords, mode]);

  const byGol = useMemo(() => {
    return groupRecords(
      filteredRecords,
      (r) => ({ key: r.gol || 'Tanpa Gol', label: r.gol || 'Tanpa Gol' }),
      (a, b) => a.label.localeCompare(b.label, 'id', { numeric: true })
    );
  }, [filteredRecords]);

  const byAlamat = useMemo(() => {
    return groupRecords(
      filteredRecords,
      (r) => {
        const addr = (r.alamat ?? '').trim();
        return { key: addr || '__EMPTY__', label: addr || 'Tanpa Alamat' };
      },
      (a, b) => a.label.localeCompare(b.label, 'id', { numeric: true })
    );
  }, [filteredRecords]);

  const totalByMonth = useMemo(() => sumAgg(byMonth, 'TOTAL TAHUNAN'), [byMonth]);
  const totalByGol = useMemo(() => sumAgg(byGol, 'TOTAL'), [byGol]);
  const totalByAlamat = useMemo(() => sumAgg(byAlamat, 'TOTAL'), [byAlamat]);

  const maxMonthTagihan = useMemo(
    () => Math.max(1, ...byMonth.map((m) => m.tagihan)),
    [byMonth]
  );

  const scopedCash = useMemo(() => {
    return cashTransactions
      .filter((tx) => {
        if (mode === 'bulanan') {
          if (selectedPeriode === 'ALL') return true;
          return tx.periode === selectedPeriode;
        }
        if (mode === 'tahunan') {
          const txYear = /^\d{4}-/.test(tx.tanggal)
            ? tx.tanggal.slice(0, 4)
            : extractYear(tx.periode);
          if (selectedYear && txYear !== selectedYear) return false;
          if (filterMonth !== 'ALL') {
            return extractCashMonthNumber(tx.tanggal, tx.periode) === parseInt(filterMonth, 10);
          }
          return true;
        }
        return true;
      })
      .sort((a, b) => {
        const cmp = a.tanggal.localeCompare(b.tanggal);
        if (cmp !== 0) return cmp;
        return a.id.localeCompare(b.id);
      });
  }, [cashTransactions, mode, selectedPeriode, selectedYear, filterMonth]);

  const cashTotals = useMemo(() => {
    let pemasukan = 0;
    let pengeluaran = 0;
    for (const tx of scopedCash) {
      if (tx.jenis === 'pemasukan') pemasukan += Math.round(tx.jumlah);
      else pengeluaran += Math.round(tx.jumlah);
    }
    return { pemasukan, pengeluaran, saldo: pemasukan - pengeluaran };
  }, [scopedCash]);

  const selectedMonthLabel =
    filterMonth !== 'ALL' ? BULAN_LIST[parseInt(filterMonth, 10) - 1] ?? '' : '';

  const reportTitle =
    mode === 'bulanan'
      ? `Laporan Bulanan — ${selectedPeriode === 'ALL' ? 'Semua Bulan' : selectedPeriode || '-'}`
      : `Laporan Tahunan — ${selectedYear || '-'}${selectedMonthLabel ? ` (${selectedMonthLabel})` : ''}`;

  const activeFilterNote = [
    mode === 'tahunan' && selectedMonthLabel ? `Bulan: ${selectedMonthLabel}` : null,
    filterAlamat !== 'ALL'
      ? `Alamat: ${filterAlamat === '__EMPTY__' ? 'Tanpa Alamat' : filterAlamat}`
      : null,
    filterGol !== 'ALL' ? `Golongan: ${filterGol}` : null,
  ]
    .filter(Boolean)
    .join(' · ');

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();

    const summaryRows = [
      { Keterangan: 'Instansi', Nilai: settings.namaInstansi },
      { Keterangan: 'Jenis Laporan', Nilai: mode === 'bulanan' ? 'Laporan Bulanan' : 'Laporan Tahunan' },
      { Keterangan: mode === 'bulanan' ? 'Periode' : 'Tahun', Nilai: mode === 'bulanan' ? selectedPeriode : selectedYear },
      { Keterangan: 'Filter', Nilai: activeFilterNote || 'Semua Data' },
      { Keterangan: 'Jumlah Catatan', Nilai: summary.count },
      { Keterangan: 'Pelanggan Unik', Nilai: summary.uniqueCustomers },
      { Keterangan: 'Meter Tercatat', Nilai: summary.recordedCount },
      { Keterangan: 'Total Pemakaian (m3)', Nilai: summary.pemakaian },
      { Keterangan: 'Total Biaya Air', Nilai: summary.biayaAir },
      { Keterangan: 'Total Iuran Lampu', Nilai: summary.lampu },
      { Keterangan: 'Total Biaya Admin', Nilai: summary.admin },
      { Keterangan: 'Total Tagihan', Nilai: summary.tagihan },
      { Keterangan: 'Sudah Lunas (Rp)', Nilai: summary.paidAmount },
      { Keterangan: 'Belum Lunas (Rp)', Nilai: summary.unpaidAmount },
      { Keterangan: 'Persentase Pelunasan', Nilai: `${summary.paidPct}%` },
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), 'RINGKASAN');

    if (mode === 'tahunan') {
      const monthRows = byMonth.map((m) => ({
        Periode: m.label,
        Pelanggan: m.count,
        'Pemakaian (m3)': m.pemakaian,
        'Biaya Air': m.biayaAir,
        'Iuran Lampu': m.lampu,
        'Biaya Admin': m.admin,
        'Total Tagihan': m.tagihan,
        'Lunas (Rp)': m.paidAmount,
        'Belum Lunas (Rp)': m.unpaidAmount,
        'Pelunasan (%)': formatPercent(m.paidAmount, m.tagihan),
      }));
      monthRows.push({
        Periode: totalByMonth.label,
        Pelanggan: totalByMonth.count,
        'Pemakaian (m3)': totalByMonth.pemakaian,
        'Biaya Air': totalByMonth.biayaAir,
        'Iuran Lampu': totalByMonth.lampu,
        'Biaya Admin': totalByMonth.admin,
        'Total Tagihan': totalByMonth.tagihan,
        'Lunas (Rp)': totalByMonth.paidAmount,
        'Belum Lunas (Rp)': totalByMonth.unpaidAmount,
        'Pelunasan (%)': formatPercent(totalByMonth.paidAmount, totalByMonth.tagihan),
      });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(monthRows), 'PER_BULAN');
    }

    const golRows = byGol.map((g) => ({
      Golongan: g.label,
      'Jumlah Data': g.count,
      'Pemakaian (m3)': g.pemakaian,
      'Biaya Air': g.biayaAir,
      'Iuran Lampu': g.lampu,
      'Biaya Admin': g.admin,
      'Total Tagihan': g.tagihan,
      'Lunas (Rp)': g.paidAmount,
      'Belum Lunas (Rp)': g.unpaidAmount,
      'Pelunasan (%)': formatPercent(g.paidAmount, g.tagihan),
    }));
    golRows.push({
      Golongan: totalByGol.label,
      'Jumlah Data': totalByGol.count,
      'Pemakaian (m3)': totalByGol.pemakaian,
      'Biaya Air': totalByGol.biayaAir,
      'Iuran Lampu': totalByGol.lampu,
      'Biaya Admin': totalByGol.admin,
      'Total Tagihan': totalByGol.tagihan,
      'Lunas (Rp)': totalByGol.paidAmount,
      'Belum Lunas (Rp)': totalByGol.unpaidAmount,
      'Pelunasan (%)': formatPercent(totalByGol.paidAmount, totalByGol.tagihan),
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(golRows), 'PER_GOLONGAN');

    const addrRows = byAlamat.map((a) => ({
      Alamat: a.label,
      'Jumlah Data': a.count,
      'Pemakaian (m3)': a.pemakaian,
      'Total Tagihan': a.tagihan,
      'Lunas (Rp)': a.paidAmount,
      'Belum Lunas (Rp)': a.unpaidAmount,
      'Pelunasan (%)': formatPercent(a.paidAmount, a.tagihan),
    }));
    addrRows.push({
      Alamat: totalByAlamat.label,
      'Jumlah Data': totalByAlamat.count,
      'Pemakaian (m3)': totalByAlamat.pemakaian,
      'Total Tagihan': totalByAlamat.tagihan,
      'Lunas (Rp)': totalByAlamat.paidAmount,
      'Belum Lunas (Rp)': totalByAlamat.unpaidAmount,
      'Pelunasan (%)': formatPercent(totalByAlamat.paidAmount, totalByAlamat.tagihan),
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(addrRows), 'PER_ALAMAT');

    const detailRows = filteredRecords.map((r) => ({
      Periode: r.periode,
      No: r.no,
      Nama: r.nama,
      Alamat: r.alamat,
      Gol: r.gol,
      'Meter Awal': r.meterAwal,
      'Meter Akhir': r.meterAkhir === null ? '' : r.meterAkhir,
      Pemakaian: r.pemakaian,
      Tarif: r.tarif,
      Lampu: r.lampu,
      Admin: r.admin,
      Tagihan: r.tagihan,
      Status: r.statusBayar === 'lunas' ? 'Lunas' : 'Belum Lunas',
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detailRows), 'RINCIAN');

    const cashRows = scopedCash.map((tx) => {
      const qtyVal = tx.qty && tx.qty > 0 ? tx.qty : 1;
      const hargaVal =
        tx.hargaSatuan !== undefined && tx.hargaSatuan >= 0
          ? tx.hargaSatuan
          : Math.round(tx.jumlah / qtyVal);
      return {
        TANGGAL: tx.tanggal,
        URAIAN: tx.keterangan,
        JML: qtyVal,
        HARGA: hargaVal,
        TOTAL: tx.jumlah,
        'JENIS BIAYA': tx.kategori,
        JENIS: tx.jenis === 'pemasukan' ? 'Pemasukan' : 'Pengeluaran',
        PERIODE: tx.periode,
      };
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cashRows), 'KAS_MANUAL');

    const labelSafe = (mode === 'bulanan' ? selectedPeriode : selectedYear || 'Semua').replace(
      /[^a-zA-Z0-9_-]/g,
      '_'
    );
    XLSX.writeFile(
      wb,
      `Laporan_${mode === 'bulanan' ? 'Bulanan' : 'Tahunan'}_${labelSafe}.xlsx`
    );
  };

  const componentTotal = summary.biayaAir + summary.lampu + summary.admin;
  const airPct = componentTotal > 0 ? (summary.biayaAir / componentTotal) * 100 : 0;
  const lampuPct = componentTotal > 0 ? (summary.lampu / componentTotal) * 100 : 0;
  const adminPct = componentTotal > 0 ? (summary.admin / componentTotal) * 100 : 0;

  return (
    <div className="space-y-6">
      {/* Header & actions (screen only) */}
      <div className="no-print space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900">
              Laporan Bulanan &amp; Tahunan
            </h1>
            <p className="text-sm text-slate-600 mt-1">
              Ringkasan pemakaian air, pendapatan, komposisi golongan/alamat, serta status pelunasan dari{' '}
              <span className="font-mono">DATA2025</span>.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {mode !== 'kas' && (
              <>
                {onBatchCreateCash && (
                  <button
                    type="button"
                    onClick={() => setUploadModalOpen(true)}
                    className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-sky-800 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 transition-colors whitespace-nowrap"
                  >
                    <Upload className="w-4 h-4" />
                    Upload Excel
                  </button>
                )}
                <button
                  type="button"
                  onClick={handleExportExcel}
                  disabled={filteredRecords.length === 0 && scopedCash.length === 0}
                  className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 transition-colors whitespace-nowrap"
                >
                  <Download className="w-4 h-4" />
                  Export .xlsx
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  disabled={filteredRecords.length === 0 && scopedCash.length === 0}
                  className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50 transition-colors whitespace-nowrap"
                >
                  <Printer className="w-4 h-4" />
                  Cetak Laporan
                </button>
              </>
            )}
          </div>
        </div>

        {/* Mode toggle + filter bar */}
        <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="inline-flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg border border-slate-200">
              <button
                type="button"
                onClick={() => setMode('bulanan')}
                className={`inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium rounded-md transition-colors whitespace-nowrap ${
                  mode === 'bulanan'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <CalendarDays className="w-4 h-4" />
                Laporan Bulanan
              </button>
              <button
                type="button"
                onClick={() => setMode('tahunan')}
                className={`inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium rounded-md transition-colors whitespace-nowrap ${
                  mode === 'tahunan'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <CalendarRange className="w-4 h-4" />
                Laporan Tahunan
              </button>
              <button
                type="button"
                onClick={() => setMode('kas')}
                className={`inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium rounded-md transition-colors whitespace-nowrap ${
                  mode === 'kas'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <ArrowLeftRight className="w-4 h-4" />
                Pemasukan &amp; Pengeluaran
              </button>
            </div>

            {mode !== 'kas' && (
              <label className="inline-flex items-center gap-2 text-xs text-slate-600 cursor-pointer">
                <input
                  type="checkbox"
                  checked={showDetailRows}
                  onChange={(e) => setShowDetailRows(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                />
                <span>Tampilkan daftar rincian pelanggan</span>
              </label>
            )}
          </div>

          {mode !== 'kas' && (
          <div
            className={`grid grid-cols-1 sm:grid-cols-2 gap-4 pt-3 border-t border-slate-100 ${
              mode === 'tahunan' ? 'lg:grid-cols-4' : 'lg:grid-cols-3'
            }`}
          >
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                {mode === 'bulanan' ? 'Filter Bulan / Periode' : 'Pilih Tahun'}
              </label>
              {mode === 'bulanan' ? (
                <select
                  value={selectedPeriode}
                  onChange={(e) => setSelectedPeriode(e.target.value)}
                  disabled={allPeriods.length === 0}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                >
                  {allPeriods.length === 0 ? (
                    <option value="">Belum ada periode</option>
                  ) : (
                    <>
                      <option value="ALL">Semua Bulan ({allPeriods.length} periode)</option>
                      {allPeriods.map((p) => (
                        <option key={p} value={p}>
                          {p}
                        </option>
                      ))}
                    </>
                  )}
                </select>
              ) : (
                <select
                  value={selectedYear}
                  onChange={(e) => {
                    setSelectedYear(e.target.value);
                    setFilterMonth('ALL');
                  }}
                  disabled={years.length === 0}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                >
                  {years.length === 0 ? (
                    <option value="">Belum ada data</option>
                  ) : (
                    years.map((y) => (
                      <option key={y} value={y}>
                        {y === 'Tanpa Tahun' ? y : `Tahun ${y}`}
                      </option>
                    ))
                  )}
                </select>
              )}
            </div>

            {mode === 'tahunan' && (
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Filter Bulan
                </label>
                <select
                  value={filterMonth}
                  onChange={(e) => setFilterMonth(e.target.value)}
                  disabled={years.length === 0}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                >
                  <option value="ALL">Semua Bulan</option>
                  {BULAN_LIST.map((nama, idx) => {
                    const num = idx + 1;
                    const count = availableMonthsInYear.get(num);
                    const label =
                      count === undefined
                        ? nama
                        : count > 0
                          ? `${nama} (${count})`
                          : `${nama} (Kas)`;
                    return (
                      <option key={nama} value={String(num)}>
                        {label}
                      </option>
                    );
                  })}
                </select>
              </div>
            )}

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Filter Alamat
              </label>
              <select
                value={filterAlamat}
                onChange={(e) => setFilterAlamat(e.target.value)}
                disabled={baseRecords.length === 0}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                <option value="ALL">Semua Alamat ({baseRecords.length})</option>
                {alamatOptions.map(([addr, count]) => (
                  <option key={addr} value={addr}>
                    {addr} ({count})
                  </option>
                ))}
                {hasEmptyAlamat > 0 && (
                  <option value="__EMPTY__">Tanpa Alamat ({hasEmptyAlamat})</option>
                )}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Filter Golongan
              </label>
              <select
                value={filterGol}
                onChange={(e) => setFilterGol(e.target.value)}
                disabled={baseRecords.length === 0}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                <option value="ALL">Semua Golongan</option>
                {golOptions.map((g) => (
                  <option key={g} value={g}>
                    Golongan {g}
                  </option>
                ))}
              </select>
            </div>
          </div>
          )}
        </div>
      </div>

      {/* Cash Book Mode */}
      {mode === 'kas' ? (
        <CashBookView
          transactions={cashTransactions}
          records={records}
          settings={settings}
          onCreate={onCreateCash}
          onUpdate={onUpdateCash}
          onDelete={onDeleteCash}
          onBatchCreate={onBatchCreateCash}
        />
      ) : filteredRecords.length === 0 && scopedCash.length === 0 ? (
        <div className="no-print bg-white border border-slate-200 rounded-xl p-12 text-center space-y-3">
          <p className="text-sm font-medium text-slate-900">
            Belum ada data untuk ditampilkan pada laporan ini.
          </p>
          <p className="text-xs text-slate-500">
            Upload file Excel langsung ke laporan atau tambahkan catatan meter pada menu DATA2025 terlebih dahulu.
          </p>
          {onBatchCreateCash && (
            <button
              type="button"
              onClick={() => setUploadModalOpen(true)}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 transition-colors"
            >
              <Upload className="w-4 h-4" />
              Upload File Excel
            </button>
          )}
        </div>
      ) : (
        <div className="print-container bg-white border border-slate-200 rounded-xl p-6 sm:p-8 space-y-6">
          {/* Official Report Header */}
          <div className="border-b-2 border-slate-900 pb-4 flex flex-wrap items-start justify-between gap-4">
            <div className="flex items-center gap-3">
              <img
                src="/assets/aistudio/LOGO_a3373046.png"
                alt="Logo Tirta Katu"
                className="w-12 h-12 object-contain shrink-0"
              />
              <div>
                <p className="text-xs font-semibold text-sky-700 uppercase tracking-wider">
                  {mode === 'bulanan' ? 'Laporan Keuangan & Pemakaian Air Bulanan' : 'Laporan Keuangan & Pemakaian Air Tahunan'}
                </p>
                <h2 className="text-xl font-bold text-slate-900 mt-0.5">
                  {settings.namaInstansi}
                </h2>
                <p className="text-xs text-slate-600 mt-0.5">
                  {settings.alamatKantor}
                  {settings.telepon ? ` · Telp/WA: ${settings.telepon}` : ''}
                </p>
              </div>
            </div>
            <div className="text-left sm:text-right text-xs text-slate-700 space-y-1">
              <p className="text-sm font-bold text-slate-900">{reportTitle}</p>
              <p>
                {activeFilterNote ? activeFilterNote : 'Cakupan: Semua Alamat & Golongan'}
              </p>
              <p className="font-mono tabular-nums text-slate-600">
                {mode === 'tahunan'
                  ? `${byMonth.length} bulan · ${summary.count} data catatan`
                  : `${summary.count} pelanggan · ${summary.recordedCount} meter tercatat`}
              </p>
            </div>
          </div>

          {/* KPI Strip */}
          <section className="bg-slate-200 border border-slate-200 rounded-xl overflow-hidden grid grid-cols-2 lg:grid-cols-4 gap-px print-break-inside-avoid">
            <div className="bg-white p-4">
              <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
                <Users className="w-3.5 h-3.5" />
                <span>{mode === 'bulanan' ? 'Pelanggan Tercatat' : 'Total Catatan'}</span>
              </div>
              <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
                {formatAngka(summary.count)}
              </p>
              <p className="text-xs text-slate-500 mt-1">
                {mode === 'bulanan'
                  ? `${summary.recordedCount} meter akhir terisi`
                  : `${summary.uniqueCustomers} pelanggan unik · ${byMonth.length} bulan`}
              </p>
            </div>

            <div className="bg-white p-4">
              <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
                <Droplets className="w-3.5 h-3.5" />
                <span>Total Pemakaian</span>
              </div>
              <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
                {formatAngka(summary.pemakaian)} m³
              </p>
              <p className="text-xs text-slate-500 mt-1">
                Rata-rata {formatAngka(summary.avgPemakaian)} m³ / catatan
              </p>
            </div>

            <div className="bg-white p-4">
              <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
                <Wallet className="w-3.5 h-3.5" />
                <span>Total Tagihan</span>
              </div>
              <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
                {formatRupiah(summary.tagihan)}
              </p>
              <p className="text-[11px] text-slate-500 mt-1 font-mono tabular-nums">
                Air {formatRupiah(summary.biayaAir)}
              </p>
            </div>

            <div className="bg-white p-4">
              <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
                <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
                <span>Realisasi Pembayaran</span>
              </div>
              <p className="text-xl font-bold font-mono tabular-nums text-emerald-700 mt-1.5">
                {formatRupiah(summary.paidAmount)}
              </p>
              <p className="text-xs text-slate-500 mt-1 font-mono tabular-nums">
                {summary.paidPct}% lunas · sisa {formatRupiah(summary.unpaidAmount)}
              </p>
            </div>
          </section>

          {/* Visual Composition Bars */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4 print-break-inside-avoid">
            <div className="border border-slate-200 rounded-xl p-4 space-y-2.5">
              <div className="flex items-center justify-between text-xs">
                <span className="font-semibold text-slate-900">Status Pelunasan</span>
                <span className="font-mono tabular-nums text-slate-600">
                  {summary.paidCount} Lunas / {summary.unpaidCount} Belum
                </span>
              </div>
              <div className="h-3 w-full rounded-full bg-amber-100 overflow-hidden flex">
                <div
                  className="bg-emerald-600 h-full transition-all"
                  style={{ width: `${summary.paidPct}%` }}
                />
              </div>
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs font-mono tabular-nums">
                <span className="text-emerald-700 font-semibold">
                  Lunas: {formatRupiah(summary.paidAmount)} ({summary.paidPct}%)
                </span>
                <span className="text-amber-700 font-semibold">
                  Belum: {formatRupiah(summary.unpaidAmount)} ({100 - summary.paidPct}%)
                </span>
              </div>
            </div>

            <div className="border border-slate-200 rounded-xl p-4 space-y-2.5">
              <div className="flex items-center justify-between text-xs">
                <span className="font-semibold text-slate-900">Komposisi Pendapatan</span>
                <span className="font-mono tabular-nums text-slate-600">
                  {formatRupiah(componentTotal)}
                </span>
              </div>
              <div className="h-3 w-full rounded-full bg-slate-100 overflow-hidden flex">
                <div className="bg-sky-700 h-full" style={{ width: `${airPct}%` }} />
                <div className="bg-amber-500 h-full" style={{ width: `${lampuPct}%` }} />
                <div className="bg-slate-500 h-full" style={{ width: `${adminPct}%` }} />
              </div>
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-[11px] font-mono tabular-nums text-slate-700">
                <span className="inline-flex items-center gap-1.5">
                  <span className="w-2 h-2 rounded-full bg-sky-700 inline-block" />
                  Air: {formatRupiah(summary.biayaAir)}
                </span>
                <span className="inline-flex items-center gap-1.5">
                  <span className="w-2 h-2 rounded-full bg-amber-500 inline-block" />
                  Lampu: {formatRupiah(summary.lampu)}
                </span>
                <span className="inline-flex items-center gap-1.5">
                  <span className="w-2 h-2 rounded-full bg-slate-500 inline-block" />
                  Admin: {formatRupiah(summary.admin)}
                </span>
              </div>
            </div>
          </div>

          {/* Annual Monthly Bar Chart & Table */}
          {mode === 'tahunan' && byMonth.length > 0 && (
            <section className="space-y-4 print-break-inside-avoid">
              <div className="flex items-center justify-between">
                <h3 className="text-sm font-bold text-slate-900">
                  Grafik Tagihan &amp; Pelunasan per Bulan ({selectedYear})
                </h3>
                <div className="flex items-center gap-3 text-[11px] text-slate-600">
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-2.5 h-2.5 rounded-xs bg-sky-700 inline-block" />
                    Lunas
                  </span>
                  <span className="inline-flex items-center gap-1.5">
                    <span className="w-2.5 h-2.5 rounded-xs bg-amber-400 inline-block" />
                    Belum Lunas
                  </span>
                </div>
              </div>

              <div className="border border-slate-200 rounded-xl p-4">
                <div className="grid grid-cols-4 sm:grid-cols-6 md:grid-cols-12 gap-2 items-end h-44">
                  {byMonth.map((m) => {
                    const paidH = maxMonthTagihan > 0 ? (m.paidAmount / maxMonthTagihan) * 100 : 0;
                    const unpaidH =
                      maxMonthTagihan > 0 ? (m.unpaidAmount / maxMonthTagihan) * 100 : 0;
                    return (
                      <div
                        key={m.key}
                        className="flex flex-col items-center h-full justify-end gap-1.5 group"
                        title={`${m.label}: Tagihan ${formatRupiah(m.tagihan)} (Lunas ${formatRupiah(m.paidAmount)}, Belum ${formatRupiah(m.unpaidAmount)})`}
                      >
                        <span className="text-[9px] font-mono tabular-nums text-slate-500 whitespace-nowrap">
                          {m.tagihan >= 1_000_000
                            ? `${(m.tagihan / 1_000_000).toFixed(1)}jt`
                            : m.tagihan >= 1_000
                              ? `${Math.round(m.tagihan / 1_000)}rb`
                              : String(m.tagihan)}
                        </span>
                        <div className="w-full max-w-9 flex-1 flex flex-col justify-end rounded-t-md overflow-hidden bg-slate-100">
                          <div
                            className="w-full bg-amber-400 transition-all"
                            style={{ height: `${unpaidH}%` }}
                          />
                          <div
                            className="w-full bg-sky-700 transition-all"
                            style={{ height: `${paidH}%` }}
                          />
                        </div>
                        <span className="text-[10px] font-semibold text-slate-700 truncate max-w-full">
                          {shortPeriodeLabel(m.label)}
                        </span>
                      </div>
                    );
                  })}
                </div>
              </div>

              <div>
                <h3 className="text-sm font-bold text-slate-900 mb-2">
                  Rekap per Bulan ({selectedYear})
                </h3>
                <div className="overflow-x-auto border border-slate-300 rounded-lg">
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-slate-100 text-slate-900">
                        <th className="border-b border-slate-300 px-3 py-2 text-left font-semibold">
                          Periode
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Pelanggan
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Pemakaian (m³)
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Biaya Air
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Lampu
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Admin
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Total Tagihan
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Lunas
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Belum Lunas
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          % Lunas
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {byMonth.map((m) => (
                        <tr key={m.key} className="hover:bg-slate-50 print-break-inside-avoid">
                          <td className="border-b border-slate-200 px-3 py-2 font-medium text-slate-900">
                            {m.label}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                            {formatAngka(m.count)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                            {formatAngka(m.pemakaian)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                            {formatRupiah(m.biayaAir)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                            {formatRupiah(m.lampu)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                            {formatRupiah(m.admin)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums font-semibold text-slate-900">
                            {formatRupiah(m.tagihan)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-emerald-700">
                            {formatRupiah(m.paidAmount)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-amber-700">
                            {formatRupiah(m.unpaidAmount)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                            {formatPercent(m.paidAmount, m.tagihan)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                    <tfoot>
                      <tr className="bg-slate-50 font-bold text-slate-900">
                        <td className="px-3 py-2.5">{totalByMonth.label}</td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                          {formatAngka(totalByMonth.count)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                          {formatAngka(totalByMonth.pemakaian)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                          {formatRupiah(totalByMonth.biayaAir)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                          {formatRupiah(totalByMonth.lampu)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                          {formatRupiah(totalByMonth.admin)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                          {formatRupiah(totalByMonth.tagihan)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-emerald-700">
                          {formatRupiah(totalByMonth.paidAmount)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-amber-700">
                          {formatRupiah(totalByMonth.unpaidAmount)}
                        </td>
                        <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                          {formatPercent(totalByMonth.paidAmount, totalByMonth.tagihan)}
                        </td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </div>
            </section>
          )}

          {/* Rekap per Golongan */}
          <section className="print-break-inside-avoid">
            <h3 className="text-sm font-bold text-slate-900 mb-2">
              Rekap per Golongan Tarif
            </h3>
            <div className="overflow-x-auto border border-slate-300 rounded-lg">
              <table className="w-full text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100 text-slate-900">
                    <th className="border-b border-slate-300 px-3 py-2 text-left font-semibold">
                      Golongan
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Jumlah Data
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Pemakaian (m³)
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Biaya Air
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Lampu
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Admin
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Total Tagihan
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Lunas
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Belum Lunas
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {byGol.map((g) => (
                    <tr key={g.key} className="hover:bg-slate-50">
                      <td className="border-b border-slate-200 px-3 py-2 font-mono font-semibold text-slate-900">
                        {g.label}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatAngka(g.count)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatAngka(g.pemakaian)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatRupiah(g.biayaAir)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatRupiah(g.lampu)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatRupiah(g.admin)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums font-semibold text-slate-900">
                        {formatRupiah(g.tagihan)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-emerald-700">
                        {formatRupiah(g.paidAmount)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-amber-700">
                        {formatRupiah(g.unpaidAmount)}
                      </td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr className="bg-slate-50 font-bold text-slate-900">
                    <td className="px-3 py-2.5">{totalByGol.label}</td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatAngka(totalByGol.count)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatAngka(totalByGol.pemakaian)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatRupiah(totalByGol.biayaAir)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatRupiah(totalByGol.lampu)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatRupiah(totalByGol.admin)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatRupiah(totalByGol.tagihan)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-emerald-700">
                      {formatRupiah(totalByGol.paidAmount)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-amber-700">
                      {formatRupiah(totalByGol.unpaidAmount)}
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </section>

          {/* Rekap per Alamat */}
          <section className="print-break-inside-avoid">
            <h3 className="text-sm font-bold text-slate-900 mb-2">
              Rekap per Alamat / Wilayah
            </h3>
            <div className="overflow-x-auto border border-slate-300 rounded-lg">
              <table className="w-full text-xs border-collapse">
                <thead>
                  <tr className="bg-slate-100 text-slate-900">
                    <th className="border-b border-slate-300 px-3 py-2 text-left font-semibold">
                      Alamat / Wilayah
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Jumlah Data
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Pemakaian (m³)
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Total Tagihan
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Lunas
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      Belum Lunas
                    </th>
                    <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                      % Lunas
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {byAlamat.map((a) => (
                    <tr key={a.key} className="hover:bg-slate-50">
                      <td className="border-b border-slate-200 px-3 py-2 font-medium text-slate-900">
                        {a.label}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatAngka(a.count)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatAngka(a.pemakaian)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums font-semibold text-slate-900">
                        {formatRupiah(a.tagihan)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-emerald-700">
                        {formatRupiah(a.paidAmount)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-amber-700">
                        {formatRupiah(a.unpaidAmount)}
                      </td>
                      <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                        {formatPercent(a.paidAmount, a.tagihan)}
                      </td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr className="bg-slate-50 font-bold text-slate-900">
                    <td className="px-3 py-2.5">{totalByAlamat.label}</td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatAngka(totalByAlamat.count)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatAngka(totalByAlamat.pemakaian)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatRupiah(totalByAlamat.tagihan)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-emerald-700">
                      {formatRupiah(totalByAlamat.paidAmount)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums text-amber-700">
                      {formatRupiah(totalByAlamat.unpaidAmount)}
                    </td>
                    <td className="px-2.5 py-2.5 text-right font-mono tabular-nums">
                      {formatPercent(totalByAlamat.paidAmount, totalByAlamat.tagihan)}
                    </td>
                  </tr>
                </tfoot>
              </table>
            </div>
          </section>

          {/* Optional Customer Detail Table */}
          {showDetailRows && (
            <section>
              <h3 className="text-sm font-bold text-slate-900 mb-2">
                Daftar Rincian Pelanggan ({filteredRecords.length} baris)
              </h3>
              <div className="overflow-x-auto border border-slate-300 rounded-lg">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="bg-slate-100 text-slate-900">
                      {mode === 'tahunan' && (
                        <th className="border-b border-slate-300 px-2.5 py-2 text-left font-semibold">
                          Periode
                        </th>
                      )}
                      <th className="border-b border-slate-300 px-2 py-2 text-center font-semibold">
                        No
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-left font-semibold">
                        Nama
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-left font-semibold">
                        Alamat
                      </th>
                      <th className="border-b border-slate-300 px-2 py-2 text-center font-semibold">
                        Gol
                      </th>
                      <th className="border-b border-slate-300 px-2 py-2 text-right font-semibold">
                        Pakai
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                        Tagihan
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-center font-semibold">
                        Status
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRecords.map((r) => (
                      <tr key={r.id} className="hover:bg-slate-50 print-break-inside-avoid">
                        {mode === 'tahunan' && (
                          <td className="border-b border-slate-200 px-2.5 py-1.5 text-slate-700 whitespace-nowrap">
                            {r.periode}
                          </td>
                        )}
                        <td className="border-b border-slate-200 px-2 py-1.5 text-center font-mono tabular-nums">
                          {r.no}
                        </td>
                        <td className="border-b border-slate-200 px-2.5 py-1.5 font-medium text-slate-900">
                          {r.nama}
                        </td>
                        <td className="border-b border-slate-200 px-2.5 py-1.5 text-slate-700">
                          {r.alamat || '-'}
                        </td>
                        <td className="border-b border-slate-200 px-2 py-1.5 text-center font-mono">
                          {r.gol}
                        </td>
                        <td className="border-b border-slate-200 px-2 py-1.5 text-right font-mono tabular-nums">
                          {formatAngka(r.pemakaian)} m³
                        </td>
                        <td className="border-b border-slate-200 px-2.5 py-1.5 text-right font-mono tabular-nums font-semibold">
                          {formatRupiah(r.tagihan)}
                        </td>
                        <td className="border-b border-slate-200 px-2.5 py-1.5 text-center">
                          <span
                            className={`font-semibold ${
                              r.statusBayar === 'lunas' ? 'text-emerald-700' : 'text-amber-700'
                            }`}
                          >
                            {r.statusBayar === 'lunas' ? 'Lunas' : 'Belum'}
                          </span>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          )}

          {/* Rekap Pemasukan & Pengeluaran (Input Manual) */}
          <section className="print-break-inside-avoid space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-sm font-bold text-slate-900">
                Rekap Kas: Pemasukan &amp; Pengeluaran (Input Manual)
              </h3>
              <div className="no-print flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  onClick={() => {
                    setEditingCashTx(null);
                    setCashModalOpen(true);
                  }}
                  className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-semibold text-white bg-sky-700 rounded-md hover:bg-sky-800 transition-colors whitespace-nowrap"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Tambah Kas
                </button>
                <button
                  type="button"
                  onClick={() => setMode('kas')}
                  className="text-xs font-semibold text-sky-700 hover:text-sky-800 hover:underline whitespace-nowrap"
                >
                  Kelola Pemasukan &amp; Pengeluaran →
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <div className="border border-slate-200 rounded-lg p-3.5 bg-emerald-50/40">
                <p className="text-xs text-slate-600">Total Pemasukan</p>
                <p className="text-base font-bold font-mono tabular-nums text-emerald-700 mt-1">
                  {formatRupiah(cashTotals.pemasukan)}
                </p>
              </div>
              <div className="border border-slate-200 rounded-lg p-3.5 bg-rose-50/40">
                <p className="text-xs text-slate-600">Total Pengeluaran</p>
                <p className="text-base font-bold font-mono tabular-nums text-rose-700 mt-1">
                  {formatRupiah(cashTotals.pengeluaran)}
                </p>
              </div>
              <div className="border border-slate-200 rounded-lg p-3.5 bg-sky-50/40">
                <p className="text-xs text-slate-600">Saldo Kas Bersih</p>
                <p
                  className={`text-base font-bold font-mono tabular-nums mt-1 ${
                    cashTotals.saldo >= 0 ? 'text-sky-700' : 'text-rose-700'
                  }`}
                >
                  {formatRupiah(cashTotals.saldo)}
                </p>
              </div>
            </div>

            {scopedCash.length > 0 && (
              <div className="overflow-x-auto border border-slate-300 rounded-lg">
                <table className="w-full text-xs border-collapse">
                  <thead>
                    <tr className="bg-slate-100 text-slate-900 uppercase">
                      <th className="border-b border-slate-300 px-2.5 py-2 text-left font-semibold whitespace-nowrap">
                        TANGGAL
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-left font-semibold">
                        URAIAN
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold whitespace-nowrap">
                        JML
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold whitespace-nowrap">
                        HARGA
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold whitespace-nowrap">
                        TOTAL
                      </th>
                      <th className="border-b border-slate-300 px-2.5 py-2 text-left font-semibold whitespace-nowrap">
                        JENIS BIAYA
                      </th>
                      <th className="no-print border-b border-slate-300 px-2.5 py-2 text-center font-semibold w-20">
                        AKSI
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {scopedCash.map((tx) => {
                      const qtyVal = tx.qty && tx.qty > 0 ? tx.qty : 1;
                      const hargaVal =
                        tx.hargaSatuan !== undefined && tx.hargaSatuan >= 0
                          ? tx.hargaSatuan
                          : Math.round(tx.jumlah / qtyVal);
                      return (
                        <tr key={tx.id} className="hover:bg-slate-50">
                          <td className="border-b border-slate-200 px-2.5 py-1.5 font-mono tabular-nums whitespace-nowrap">
                            {tx.tanggal}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-1.5 font-medium text-slate-900">
                            {tx.keterangan}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-1.5 text-right font-mono tabular-nums whitespace-nowrap">
                            {formatAngka(qtyVal)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-1.5 text-right font-mono tabular-nums whitespace-nowrap">
                            {formatRupiah(hargaVal)}
                          </td>
                          <td
                            className={`border-b border-slate-200 px-2.5 py-1.5 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                              tx.jenis === 'pemasukan' ? 'text-emerald-700' : 'text-rose-700'
                            }`}
                          >
                            {tx.jenis === 'pemasukan' ? '+' : '-'} {formatRupiah(tx.jumlah)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-1.5 text-slate-700 whitespace-nowrap">
                            <span className="font-medium text-slate-900">{tx.kategori}</span>
                            <span
                              className={`ml-1.5 text-[10px] font-semibold ${
                                tx.jenis === 'pemasukan' ? 'text-emerald-700' : 'text-rose-700'
                              }`}
                            >
                              ({tx.jenis === 'pemasukan' ? 'Masuk' : 'Keluar'})
                            </span>
                          </td>
                          <td className="no-print border-b border-slate-200 px-2 py-1 text-center">
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => {
                                  setEditingCashTx(tx);
                                  setCashModalOpen(true);
                                }}
                                title={tx.jenis === 'pemasukan' ? 'Edit pemasukan' : 'Edit pengeluaran'}
                                aria-label={tx.jenis === 'pemasukan' ? 'Edit pemasukan' : 'Edit pengeluaran'}
                                className="p-1.5 text-slate-500 hover:text-sky-700 hover:bg-sky-50 rounded transition-colors"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setDeleteCashTarget(tx)}
                                title={tx.jenis === 'pemasukan' ? 'Hapus pemasukan' : 'Hapus pengeluaran'}
                                aria-label={tx.jenis === 'pemasukan' ? 'Hapus pemasukan' : 'Hapus pengeluaran'}
                                className="p-1.5 text-slate-500 hover:text-rose-700 hover:bg-rose-50 rounded transition-colors"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </section>

          {/* Printable Signature Footer */}
          <div className="pt-6 border-t border-slate-200 flex flex-wrap items-end justify-between gap-6 text-xs text-slate-700 print-break-inside-avoid">
            <p className="text-[11px] text-slate-500">
              Dicetak dari {settings.namaInstansi} · {reportTitle}
            </p>
            <div className="text-center sm:text-right">
              <p>
                {settings.kota || '................'}, ______________________
              </p>
              <div className="h-14" />
              <p className="font-semibold text-slate-900 underline underline-offset-4">
                {settings.namaPetugas.trim() || '..................'}
              </p>
              <p className="mt-1 text-slate-600">Petugas / Bendahara</p>
            </div>
          </div>
        </div>
      )}

      <CashTransactionModal
        open={cashModalOpen}
        editingTx={editingCashTx}
        defaultKind="pengeluaran"
        defaultPeriode={
          mode === 'bulanan' && selectedPeriode !== 'ALL'
            ? selectedPeriode
            : settings.periodeAktif
        }
        onClose={() => {
          setCashModalOpen(false);
          setEditingCashTx(null);
        }}
        onSubmit={async (payload, editingId) => {
          if (editingId) {
            await onUpdateCash(editingId, payload);
          } else {
            await onCreateCash(payload);
          }
          setEditingCashTx(null);
        }}
      />

      {deleteCashTarget && (
        <div className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
          <div className="bg-white rounded-xl border border-slate-200 max-w-sm w-full p-5 space-y-4 shadow-lg">
            <h3 className="text-base font-bold text-slate-900">Hapus Transaksi Kas?</h3>
            <p className="text-sm text-slate-600">
              Transaksi <strong>{deleteCashTarget.keterangan}</strong> sebesar{' '}
              <strong className="font-mono">{formatRupiah(deleteCashTarget.jumlah)}</strong> akan
              dihapus permanen dari database.
            </p>
            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                disabled={deletingCash}
                onClick={() => setDeleteCashTarget(null)}
                className="px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={deletingCash}
                onClick={async () => {
                  setDeletingCash(true);
                  try {
                    await onDeleteCash(deleteCashTarget.id);
                    setDeleteCashTarget(null);
                  } finally {
                    setDeletingCash(false);
                  }
                }}
                className="px-3.5 py-2 text-sm font-semibold text-white bg-rose-700 rounded-lg hover:bg-rose-800 disabled:opacity-50"
              >
                {deletingCash ? 'Menghapus...' : 'Hapus'}
              </button>
            </div>
          </div>
        </div>
      )}
      {onBatchCreateCash && (
        <ReportExcelUploadModal
          open={uploadModalOpen}
          onClose={() => setUploadModalOpen(false)}
          settings={settings}
          defaultPeriode={
            mode === 'bulanan' && selectedPeriode !== 'ALL'
              ? selectedPeriode
              : settings.periodeAktif
          }
          scope="both"
          onImportMeter={onImportMeterExcel}
          onImportCash={onBatchCreateCash}
          onSuccess={({ meterPeriods, cashPeriods }) => {
            const firstPeriode = meterPeriods[0] ?? cashPeriods[0];
            if (mode === 'bulanan' && firstPeriode && selectedPeriode !== 'ALL') {
              setSelectedPeriode(firstPeriode);
            } else if (mode === 'tahunan' && firstPeriode) {
              const yr = extractYear(firstPeriode);
              if (yr && yr !== 'Tanpa Tahun') {
                setSelectedYear(yr);
                setFilterMonth('ALL');
              }
            }
          }}
        />
      )}
    </div>
  );
}
