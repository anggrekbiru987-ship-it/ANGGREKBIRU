import { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Plus,
  Pencil,
  Trash2,
  Printer,
  Download,
  Upload,
  Search,
  TrendingUp,
  TrendingDown,
  Wallet,
  Droplets,
  X,
  CheckCircle2,
  AlertCircle,
} from 'lucide-react';
import { ReportExcelUploadModal } from './ReportExcelUploadModal';
import {
  CASH_CATEGORIES,
  FIELD_LIMITS,
  type CashKind,
  type CashTransaction,
  type CashTransactionInput,
  type UtilitySettings,
  type WaterMeterRecord,
} from '../types';
import {
  comparePeriodeAsc,
  formatAngka,
  formatRupiah,
  parseLooseNumber,
  parsePeriodeOrder,
} from '../utils/terbilang';

interface CashBookViewProps {
  transactions: CashTransaction[];
  records: WaterMeterRecord[];
  settings: UtilitySettings;
  onCreate: (input: CashTransactionInput) => Promise<void>;
  onUpdate: (id: string, input: CashTransactionInput) => Promise<void>;
  onDelete: (id: string) => Promise<void>;
  onBatchCreate?: (
    inputs: CashTransactionInput[],
    onProgress: (done: number, total: number) => void
  ) => Promise<number>;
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

function todayIso(): string {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
}

function dateToPeriodeLabel(isoDate: string): string {
  const match = isoDate.match(/^(\d{4})-(\d{2})-\d{2}$/);
  if (!match) return '';
  const year = match[1];
  const monthIdx = parseInt(match[2], 10) - 1;
  if (monthIdx < 0 || monthIdx > 11) return '';
  return `${BULAN_ID[monthIdx]} ${year}`;
}

function extractYearFromTx(tx: CashTransaction): string {
  if (/^\d{4}-/.test(tx.tanggal)) return tx.tanggal.slice(0, 4);
  const order = parsePeriodeOrder(tx.periode);
  if (order > 0) return String(Math.floor(order / 100));
  const match = tx.periode.match(/\b(19\d{2}|20\d{2})\b/);
  return match ? match[1] : 'Tanpa Tahun';
}

function extractYearFromPeriode(periode: string): string {
  const order = parsePeriodeOrder(periode);
  if (order > 0) return String(Math.floor(order / 100));
  const match = periode.match(/\b(19\d{2}|20\d{2})\b/);
  return match ? match[1] : 'Tanpa Tahun';
}

function formatDateId(isoDate: string): string {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoDate;
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function normalizeIsoDate(raw: string): string {
  const trimmed = String(raw ?? '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) return trimmed;
  const dmy = trimmed.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
  if (dmy) {
    return `${dmy[3]}-${dmy[2].padStart(2, '0')}-${dmy[1].padStart(2, '0')}`;
  }
  return todayIso();
}

function parseReadableError(err: unknown, fallback: string): string {
  if (!(err instanceof Error)) return fallback;
  try {
    const parsed = JSON.parse(err.message);
    if (parsed && typeof parsed.error === 'string' && parsed.error.trim()) {
      return parsed.error;
    }
  } catch {
    // Plain error message
  }
  return err.message || fallback;
}

export interface CashTransactionModalProps {
  open: boolean;
  editingTx: CashTransaction | null;
  defaultKind?: CashKind;
  defaultPeriode?: string;
  onClose: () => void;
  onSubmit: (payload: CashTransactionInput, editingId?: string) => Promise<void>;
}

export function CashTransactionModal({
  open,
  editingTx,
  defaultKind = 'pengeluaran',
  defaultPeriode = '',
  onClose,
  onSubmit,
}: CashTransactionModalProps) {
  const [formTanggal, setFormTanggal] = useState<string>(todayIso());
  const [formJenis, setFormJenis] = useState<CashKind>(defaultKind);
  const [formKategori, setFormKategori] = useState<string>(CASH_CATEGORIES[defaultKind][0]);
  const [formCustomKategori, setFormCustomKategori] = useState<string>('');
  const [formKeterangan, setFormKeterangan] = useState<string>('');
  const [formQty, setFormQty] = useState<string>('1');
  const [formHarga, setFormHarga] = useState<string>('');
  const [formPeriode, setFormPeriode] = useState<string>(
    defaultPeriode || dateToPeriodeLabel(todayIso())
  );
  const [saving, setSaving] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!open) return;
    setError(null);
    if (editingTx) {
      const presets = CASH_CATEGORIES[editingTx.jenis];
      const isPreset = presets.includes(editingTx.kategori);
      const qtyVal = editingTx.qty && Number.isFinite(editingTx.qty) && editingTx.qty > 0 ? editingTx.qty : 1;
      const rawHarga =
        editingTx.hargaSatuan !== undefined && Number.isFinite(editingTx.hargaSatuan) && editingTx.hargaSatuan > 0
          ? editingTx.hargaSatuan
          : qtyVal > 0 && editingTx.jumlah > 0
            ? Math.round(editingTx.jumlah / qtyVal)
            : 0;
      const safeDate = normalizeIsoDate(editingTx.tanggal);
      setFormJenis(editingTx.jenis);
      setFormTanggal(safeDate);
      setFormKategori(isPreset ? editingTx.kategori : '__CUSTOM__');
      setFormCustomKategori(isPreset ? '' : editingTx.kategori);
      setFormKeterangan(editingTx.keterangan);
      setFormQty(String(qtyVal));
      setFormHarga(rawHarga > 0 ? String(rawHarga) : '');
      setFormPeriode(editingTx.periode.trim() || dateToPeriodeLabel(safeDate) || defaultPeriode);
    } else {
      const today = todayIso();
      setFormJenis(defaultKind);
      setFormTanggal(today);
      setFormKategori(CASH_CATEGORIES[defaultKind][0]);
      setFormCustomKategori('');
      setFormKeterangan('');
      setFormQty('1');
      setFormHarga('');
      setFormPeriode(defaultPeriode || dateToPeriodeLabel(today));
    }
  }, [open, editingTx, defaultKind, defaultPeriode]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !saving) onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, saving, onClose]);

  if (!open) return null;

  const liveQty = parseLooseNumber(formQty) ?? 0;
  const liveHarga = parseLooseNumber(formHarga) ?? 0;
  const liveTotal = liveQty > 0 && liveHarga > 0 ? Math.round(liveQty * liveHarga) : 0;

  const handleJenisChange = (nextKind: CashKind) => {
    setFormJenis(nextKind);
    setFormKategori(CASH_CATEGORIES[nextKind][0]);
    setFormCustomKategori('');
  };

  const handleTanggalChange = (nextDate: string) => {
    setFormTanggal(nextDate);
    const derived = dateToPeriodeLabel(nextDate);
    if (derived) setFormPeriode(derived);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);

    const parsedQty = parseLooseNumber(formQty);
    const parsedHarga = parseLooseNumber(formHarga);
    if (parsedQty === null || parsedQty <= 0) {
      setError('Masukkan nilai JML yang valid (lebih dari 0).');
      return;
    }
    if (parsedHarga === null || parsedHarga <= 0) {
      setError('Masukkan nominal HARGA yang valid (lebih dari 0).');
      return;
    }
    const computedTotal = Math.round(parsedQty * parsedHarga);

    const finalKategori =
      formKategori === '__CUSTOM__' ? formCustomKategori.trim() : formKategori.trim();
    if (!finalKategori) {
      setError('Jenis Biaya wajib diisi.');
      return;
    }

    if (!formKeterangan.trim()) {
      setError('Uraian transaksi wajib diisi.');
      return;
    }

    if (!/^\d{4}-\d{2}-\d{2}$/.test(formTanggal)) {
      setError('Format tanggal tidak valid.');
      return;
    }

    const payload: CashTransactionInput = {
      tanggal: formTanggal,
      jenis: formJenis,
      kategori: finalKategori.slice(0, FIELD_LIMITS.cashKategori),
      keterangan: formKeterangan.trim().slice(0, FIELD_LIMITS.cashKeterangan),
      qty: parsedQty,
      hargaSatuan: Math.round(parsedHarga),
      jumlah: computedTotal,
      periode: (formPeriode.trim() || dateToPeriodeLabel(formTanggal) || defaultPeriode || 'Januari 2025').slice(
        0,
        FIELD_LIMITS.periode
      ),
    };

    setSaving(true);
    try {
      await onSubmit(payload, editingTx?.id);
      onClose();
    } catch (err) {
      setError(parseReadableError(err, 'Gagal menyimpan transaksi.'));
    } finally {
      setSaving(false);
    }
  };

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-label={
        editingTx
          ? editingTx.jenis === 'pemasukan'
            ? 'Edit Pemasukan'
            : 'Edit Pengeluaran'
          : formJenis === 'pemasukan'
            ? 'Tambah Pemasukan Baru'
            : 'Tambah Pengeluaran Baru'
      }
      onClick={(e) => {
        if (e.target === e.currentTarget && !saving) onClose();
      }}
    >
      <form
        onSubmit={handleSubmit}
        className="bg-white border border-slate-300 rounded-xl p-5 space-y-4 shadow-xl w-full max-w-5xl max-h-[90vh] overflow-y-auto"
      >
        <div className="flex items-center justify-between border-b border-slate-100 pb-3">
          <h3 className="text-base font-bold text-slate-900">
            {editingTx
              ? formJenis === 'pemasukan'
                ? 'Edit Pemasukan'
                : 'Edit Pengeluaran'
              : formJenis === 'pemasukan'
                ? 'Tambah Pemasukan Baru'
                : 'Tambah Pengeluaran Baru'}
          </h3>
          <button
            type="button"
            disabled={saving}
            onClick={onClose}
            aria-label="Tutup form"
            className="p-1 text-slate-400 hover:text-slate-700 rounded-md disabled:opacity-50"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {error && (
          <div className="flex items-start gap-2.5 p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700">
            <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
            <span>{error}</span>
          </div>
        )}

        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="inline-flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
            <button
              type="button"
              onClick={() => handleJenisChange('pemasukan')}
              className={`px-3.5 py-1.5 text-xs font-semibold rounded-md transition-colors ${
                formJenis === 'pemasukan'
                  ? 'bg-emerald-700 text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Pemasukan
            </button>
            <button
              type="button"
              onClick={() => handleJenisChange('pengeluaran')}
              className={`px-3.5 py-1.5 text-xs font-semibold rounded-md transition-colors ${
                formJenis === 'pengeluaran'
                  ? 'bg-rose-700 text-white'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Pengeluaran
            </button>
          </div>
          <div className="flex items-center gap-2 text-xs text-slate-600">
            <label htmlFor="cash-periode-input" className="font-medium shrink-0">
              Periode:
            </label>
            <input
              id="cash-periode-input"
              type="text"
              required
              maxLength={FIELD_LIMITS.periode}
              value={formPeriode}
              onChange={(e) => setFormPeriode(e.target.value)}
              placeholder="Januari 2025"
              className="w-36 px-2.5 py-1 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
            />
          </div>
        </div>

        {/* Tabular Input Row matching TANGGAL | URAIAN | JML | HARGA | TOTAL | JENIS BIAYA */}
        <div className="overflow-x-auto border border-slate-300 rounded-lg">
          <table className="w-full text-xs border-collapse min-w-[760px]">
            <thead>
              <tr className="bg-slate-100 text-slate-900 uppercase">
                <th className="border-b border-r border-slate-300 px-2.5 py-2 text-left font-bold w-36">
                  TANGGAL
                </th>
                <th className="border-b border-r border-slate-300 px-2.5 py-2 text-left font-bold">
                  URAIAN
                </th>
                <th className="border-b border-r border-slate-300 px-2.5 py-2 text-right font-bold w-24">
                  JML
                </th>
                <th className="border-b border-r border-slate-300 px-2.5 py-2 text-right font-bold w-36">
                  HARGA
                </th>
                <th className="border-b border-r border-slate-300 px-2.5 py-2 text-right font-bold w-36">
                  TOTAL
                </th>
                <th className="border-b border-slate-300 px-2.5 py-2 text-left font-bold w-48">
                  JENIS BIAYA
                </th>
              </tr>
            </thead>
            <tbody>
              <tr className="bg-white align-top">
                <td className="border-r border-slate-200 p-2">
                  <input
                    type="date"
                    required
                    aria-label="Tanggal"
                    value={formTanggal}
                    onChange={(e) => handleTanggalChange(e.target.value)}
                    className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-sky-700"
                  />
                </td>
                <td className="border-r border-slate-200 p-2">
                  <input
                    type="text"
                    required
                    aria-label="Uraian"
                    maxLength={FIELD_LIMITS.cashKeterangan}
                    value={formKeterangan}
                    onChange={(e) => setFormKeterangan(e.target.value)}
                    placeholder={
                      formJenis === 'pemasukan'
                        ? 'Contoh: Pembayaran pasang baru'
                        : 'Contoh: Token listrik pompa'
                    }
                    className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-sky-700"
                  />
                </td>
                <td className="border-r border-slate-200 p-2">
                  <input
                    type="number"
                    min="0.01"
                    step="any"
                    required
                    aria-label="Jumlah"
                    value={formQty}
                    onChange={(e) => setFormQty(e.target.value)}
                    placeholder="1"
                    className="w-full px-2 py-1.5 text-xs text-right font-mono tabular-nums bg-white border border-slate-300 rounded focus:outline-none focus:border-sky-700"
                  />
                </td>
                <td className="border-r border-slate-200 p-2">
                  <input
                    type="number"
                    min="0.01"
                    max={FIELD_LIMITS.maxAmount}
                    step="any"
                    required
                    aria-label="Harga"
                    value={formHarga}
                    onChange={(e) => setFormHarga(e.target.value)}
                    placeholder="50000"
                    className="w-full px-2 py-1.5 text-xs text-right font-mono tabular-nums bg-white border border-slate-300 rounded focus:outline-none focus:border-sky-700"
                  />
                </td>
                <td className="border-r border-slate-200 p-2">
                  <div
                    className={`w-full px-2 py-1.5 text-xs text-right font-mono tabular-nums font-bold rounded border border-slate-200 bg-slate-50 ${
                      formJenis === 'pemasukan' ? 'text-emerald-700' : 'text-rose-700'
                    }`}
                  >
                    {formatRupiah(liveTotal)}
                  </div>
                </td>
                <td className="p-2 space-y-1.5">
                  <select
                    aria-label="Jenis Biaya"
                    value={formKategori}
                    onChange={(e) => setFormKategori(e.target.value)}
                    className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-sky-700"
                  >
                    {CASH_CATEGORIES[formJenis].map((cat) => (
                      <option key={cat} value={cat}>
                        {cat}
                      </option>
                    ))}
                    <option value="__CUSTOM__">+ Jenis Lainnya...</option>
                  </select>
                  {formKategori === '__CUSTOM__' && (
                    <input
                      type="text"
                      required
                      aria-label="Nama Jenis Biaya Baru"
                      maxLength={FIELD_LIMITS.cashKategori}
                      value={formCustomKategori}
                      onChange={(e) => setFormCustomKategori(e.target.value)}
                      placeholder="Tulis jenis biaya..."
                      className="w-full px-2 py-1.5 text-xs bg-white border border-slate-300 rounded focus:outline-none focus:border-sky-700"
                    />
                  )}
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-100">
          <button
            type="button"
            disabled={saving}
            onClick={onClose}
            className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50"
          >
            Batal
          </button>
          <button
            type="submit"
            disabled={saving}
            className={`px-4 py-2 text-sm font-semibold text-white rounded-lg disabled:opacity-50 transition-colors ${
              formJenis === 'pemasukan'
                ? 'bg-emerald-700 hover:bg-emerald-800'
                : 'bg-rose-700 hover:bg-rose-800'
            }`}
          >
            {saving
              ? 'Menyimpan...'
              : editingTx
                ? 'Simpan Perubahan'
                : formJenis === 'pemasukan'
                  ? 'Simpan Pemasukan'
                  : 'Simpan Pengeluaran'}
          </button>
        </div>
      </form>
    </div>
  );
}

export function CashBookView({
  transactions,
  records,
  settings,
  onCreate,
  onUpdate,
  onDelete,
  onBatchCreate,
}: CashBookViewProps) {
  const [scope, setScope] = useState<'all' | 'bulanan' | 'tahunan'>('all');
  const [selectedPeriode, setSelectedPeriode] = useState<string>('');
  const [selectedYear, setSelectedYear] = useState<string>('');
  const [filterKind, setFilterKind] = useState<'all' | CashKind>('all');
  const [filterCategory, setFilterCategory] = useState<string>('ALL');
  const [search, setSearch] = useState<string>('');

  // Modal form state
  const [formOpen, setFormOpen] = useState<boolean>(false);
  const [uploadOpen, setUploadOpen] = useState<boolean>(false);
  const [formDefaultKind, setFormDefaultKind] = useState<CashKind>('pengeluaran');
  const [editingTx, setEditingTx] = useState<CashTransaction | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [message, setMessage] = useState<string | null>(null);

  // Confirm delete state (no window.confirm)
  const [deleteTarget, setDeleteTarget] = useState<CashTransaction | null>(null);
  const [deleting, setDeleting] = useState<boolean>(false);

  const availablePeriods = useMemo(() => {
    const set = new Set<string>();
    for (const tx of transactions) if (tx.periode) set.add(tx.periode);
    for (const r of records) if (r.periode) set.add(r.periode);
    return Array.from(set).sort((a, b) => comparePeriodeAsc(b, a));
  }, [transactions, records]);

  const availableYears = useMemo(() => {
    const set = new Set<string>();
    for (const tx of transactions) set.add(extractYearFromTx(tx));
    for (const r of records) set.add(extractYearFromPeriode(r.periode));
    return Array.from(set).sort((a, b) => {
      if (a === 'Tanpa Tahun') return 1;
      if (b === 'Tanpa Tahun') return -1;
      return b.localeCompare(a, 'id', { numeric: true });
    });
  }, [transactions, records]);

  useEffect(() => {
    if (availablePeriods.length > 0 && (!selectedPeriode || !availablePeriods.includes(selectedPeriode))) {
      setSelectedPeriode(availablePeriods[0]);
    }
  }, [availablePeriods, selectedPeriode]);

  useEffect(() => {
    if (availableYears.length > 0 && (!selectedYear || !availableYears.includes(selectedYear))) {
      setSelectedYear(availableYears[0]);
    }
  }, [availableYears, selectedYear]);

  const scopedTransactions = useMemo(() => {
    return transactions.filter((tx) => {
      if (scope === 'bulanan' && selectedPeriode) return tx.periode === selectedPeriode;
      if (scope === 'tahunan' && selectedYear) return extractYearFromTx(tx) === selectedYear;
      return true;
    });
  }, [transactions, scope, selectedPeriode, selectedYear]);

  const categoryOptions = useMemo(() => {
    const set = new Set<string>();
    for (const tx of scopedTransactions) {
      if (filterKind !== 'all' && tx.jenis !== filterKind) continue;
      set.add(tx.kategori);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'id'));
  }, [scopedTransactions, filterKind]);

  useEffect(() => {
    if (filterCategory !== 'ALL' && !categoryOptions.includes(filterCategory)) {
      setFilterCategory('ALL');
    }
  }, [categoryOptions, filterCategory]);

  const filteredTransactions = useMemo(() => {
    const q = search.trim().toLowerCase();
    return scopedTransactions
      .filter((tx) => {
        if (filterKind !== 'all' && tx.jenis !== filterKind) return false;
        if (filterCategory !== 'ALL' && tx.kategori !== filterCategory) return false;
        if (!q) return true;
        return (
          tx.keterangan.toLowerCase().includes(q) ||
          tx.kategori.toLowerCase().includes(q) ||
          tx.periode.toLowerCase().includes(q) ||
          tx.tanggal.includes(q)
        );
      })
      .sort((a, b) => {
        const cmpDate = a.tanggal.localeCompare(b.tanggal);
        if (cmpDate !== 0) return cmpDate;
        return a.id.localeCompare(b.id);
      });
  }, [scopedTransactions, filterKind, filterCategory, search]);

  // Water bill paid revenue reference in the same scope
  const paidWaterBillTotal = useMemo(() => {
    return records
      .filter((r) => {
        if (r.statusBayar !== 'lunas') return false;
        if (scope === 'bulanan' && selectedPeriode) return r.periode === selectedPeriode;
        if (scope === 'tahunan' && selectedYear) return extractYearFromPeriode(r.periode) === selectedYear;
        return true;
      })
      .reduce((sum, r) => sum + Math.round(r.tagihan ?? 0), 0);
  }, [records, scope, selectedPeriode, selectedYear]);

  const totals = useMemo(() => {
    let pemasukan = 0;
    let pengeluaran = 0;
    let countIn = 0;
    let countOut = 0;
    for (const tx of filteredTransactions) {
      if (tx.jenis === 'pemasukan') {
        pemasukan += Math.round(tx.jumlah);
        countIn += 1;
      } else {
        pengeluaran += Math.round(tx.jumlah);
        countOut += 1;
      }
    }
    return {
      pemasukan,
      pengeluaran,
      saldo: pemasukan - pengeluaran,
      countIn,
      countOut,
    };
  }, [filteredTransactions]);

  const byCategory = useMemo(() => {
    const map = new Map<string, { jenis: CashKind; kategori: string; count: number; total: number }>();
    for (const tx of filteredTransactions) {
      const key = `${tx.jenis}__${tx.kategori}`;
      const existing = map.get(key);
      if (existing) {
        existing.count += 1;
        existing.total += Math.round(tx.jumlah);
      } else {
        map.set(key, {
          jenis: tx.jenis,
          kategori: tx.kategori,
          count: 1,
          total: Math.round(tx.jumlah),
        });
      }
    }
    return Array.from(map.values()).sort((a, b) => {
      if (a.jenis !== b.jenis) return a.jenis === 'pemasukan' ? -1 : 1;
      return b.total - a.total;
    });
  }, [filteredTransactions]);

  const byMonth = useMemo(() => {
    const map = new Map<
      string,
      { periode: string; pemasukan: number; pengeluaran: number; count: number }
    >();
    for (const tx of filteredTransactions) {
      const key = tx.periode || 'Tanpa Periode';
      const existing = map.get(key);
      const amt = Math.round(tx.jumlah);
      if (existing) {
        existing.count += 1;
        if (tx.jenis === 'pemasukan') existing.pemasukan += amt;
        else existing.pengeluaran += amt;
      } else {
        map.set(key, {
          periode: key,
          pemasukan: tx.jenis === 'pemasukan' ? amt : 0,
          pengeluaran: tx.jenis === 'pengeluaran' ? amt : 0,
          count: 1,
        });
      }
    }
    return Array.from(map.values()).sort((a, b) => comparePeriodeAsc(a.periode, b.periode));
  }, [filteredTransactions]);

  const scopeLabel =
    scope === 'bulanan'
      ? `Bulan ${selectedPeriode || '-'}`
      : scope === 'tahunan'
        ? selectedYear === 'Tanpa Tahun'
          ? 'Tanpa Tahun'
          : `Tahun ${selectedYear || '-'}`
        : 'Semua Periode';

  const openCreateForm = (kind: CashKind) => {
    setEditingTx(null);
    setFormDefaultKind(kind);
    setError(null);
    setMessage(null);
    setFormOpen(true);
  };

  const openEditForm = (tx: CashTransaction) => {
    setEditingTx(tx);
    setFormDefaultKind(tx.jenis);
    setError(null);
    setMessage(null);
    setFormOpen(true);
  };

  const handleModalSubmit = async (payload: CashTransactionInput, editingId?: string) => {
    setError(null);
    setMessage(null);
    if (editingId) {
      await onUpdate(editingId, payload);
      setMessage('Transaksi berhasil diperbarui.');
    } else {
      await onCreate(payload);
      setMessage(
        `${payload.jenis === 'pemasukan' ? 'Pemasukan' : 'Pengeluaran'} sebesar ${formatRupiah(payload.jumlah)} berhasil ditambahkan.`
      );
    }
    setEditingTx(null);
  };

  const handleConfirmDelete = async () => {
    if (!deleteTarget) return;
    setDeleting(true);
    setError(null);
    try {
      await onDelete(deleteTarget.id);
      setMessage('Transaksi berhasil dihapus.');
      setDeleteTarget(null);
    } catch (err) {
      setError(parseReadableError(err, 'Gagal menghapus transaksi.'));
    } finally {
      setDeleting(false);
    }
  };

  const handleExportExcel = () => {
    const wb = XLSX.utils.book_new();

    const summarySheet = [
      { Keterangan: 'Instansi', Nilai: settings.namaInstansi },
      { Keterangan: 'Cakupan', Nilai: scopeLabel },
      { Keterangan: 'Total Pemasukan Manual', Nilai: totals.pemasukan },
      { Keterangan: 'Total Pengeluaran Manual', Nilai: totals.pengeluaran },
      { Keterangan: 'Saldo Kas Bersih (Input Manual)', Nilai: totals.saldo },
      { Keterangan: 'Referensi Tagihan Air Lunas (DATA2025)', Nilai: paidWaterBillTotal },
      { Keterangan: 'Jumlah Transaksi Masuk', Nilai: totals.countIn },
      { Keterangan: 'Jumlah Transaksi Keluar', Nilai: totals.countOut },
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summarySheet), 'RINGKASAN');

    const catSheet = byCategory.map((c) => ({
      Jenis: c.jenis === 'pemasukan' ? 'Pemasukan' : 'Pengeluaran',
      Kategori: c.kategori,
      'Jumlah Transaksi': c.count,
      Total: c.total,
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(catSheet), 'PER_KATEGORI');

    const monthSheet = byMonth.map((m) => ({
      Periode: m.periode,
      'Jumlah Transaksi': m.count,
      Pemasukan: m.pemasukan,
      Pengeluaran: m.pengeluaran,
      Saldo: m.pemasukan - m.pengeluaran,
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(monthSheet), 'PER_BULAN');

    const txSheet = filteredTransactions.map((t) => {
      const qtyVal = t.qty && t.qty > 0 ? t.qty : 1;
      const hargaVal =
        t.hargaSatuan !== undefined && t.hargaSatuan >= 0
          ? t.hargaSatuan
          : Math.round(t.jumlah / qtyVal);
      return {
        TANGGAL: t.tanggal,
        URAIAN: t.keterangan,
        JML: qtyVal,
        HARGA: hargaVal,
        TOTAL: t.jumlah,
        'JENIS BIAYA': t.kategori,
        JENIS: t.jenis === 'pemasukan' ? 'Pemasukan' : 'Pengeluaran',
        PERIODE: t.periode,
      };
    });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(txSheet), 'TRANSAKSI');

    const safeLabel = scopeLabel.replace(/[^a-zA-Z0-9_-]/g, '_');
    XLSX.writeFile(wb, `Rekap_Pemasukan_Pengeluaran_${safeLabel}.xlsx`);
  };

  return (
    <div className="space-y-6">
      {/* Top Action Bar (screen only) */}
      <div className="no-print space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => openCreateForm('pemasukan')}
              className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap"
            >
              <Plus className="w-4 h-4" />
              Input Pemasukan
            </button>
            <button
              type="button"
              onClick={() => openCreateForm('pengeluaran')}
              className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-semibold text-white bg-rose-700 rounded-lg hover:bg-rose-800 transition-colors whitespace-nowrap"
            >
              <Plus className="w-4 h-4" />
              Input Pengeluaran
            </button>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            {onBatchCreate && (
              <button
                type="button"
                onClick={() => setUploadOpen(true)}
                className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-sky-800 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 transition-colors whitespace-nowrap"
              >
                <Upload className="w-4 h-4" />
                Upload Excel
              </button>
            )}
            <button
              type="button"
              onClick={handleExportExcel}
              disabled={filteredTransactions.length === 0}
              className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              <Download className="w-4 h-4" />
              Export .xlsx
            </button>
            <button
              type="button"
              onClick={() => window.print()}
              disabled={filteredTransactions.length === 0}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              <Printer className="w-4 h-4" />
              Cetak Rekap
            </button>
          </div>
        </div>

        <CashTransactionModal
          open={formOpen}
          editingTx={editingTx}
          defaultKind={formDefaultKind}
          defaultPeriode={settings.periodeAktif}
          onClose={() => {
            setFormOpen(false);
            setEditingTx(null);
          }}
          onSubmit={handleModalSubmit}
        />

        {onBatchCreate && (
          <ReportExcelUploadModal
            open={uploadOpen}
            onClose={() => setUploadOpen(false)}
            settings={settings}
            defaultPeriode={scope === 'bulanan' && selectedPeriode ? selectedPeriode : settings.periodeAktif}
            scope="cash_only"
            onImportCash={onBatchCreate}
            onSuccess={({ cashCount }) => {
              if (cashCount > 0) {
                setMessage(`Berhasil mengunggah ${cashCount} transaksi dari file Excel.`);
              }
            }}
          />
        )}

        {!formOpen && error && (
          <div className="flex items-start gap-2.5 p-3.5 rounded-xl bg-red-50 border border-red-200 text-sm text-red-700">
            <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
            <span>{error}</span>
          </div>
        )}

        {message && (
          <div className="flex items-start gap-2.5 p-3.5 rounded-xl bg-emerald-50 border border-emerald-200 text-sm text-emerald-900">
            <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
            <span>{message}</span>
          </div>
        )}

        {/* Filter Bar */}
        <div className="bg-white border border-slate-200 rounded-xl p-4 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">Rentang Waktu</label>
            <select
              value={scope}
              onChange={(e) => setScope(e.target.value as 'all' | 'bulanan' | 'tahunan')}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
            >
              <option value="all">Semua Periode</option>
              <option value="bulanan">Per Bulan</option>
              <option value="tahunan">Per Tahun</option>
            </select>
          </div>

          {scope === 'bulanan' && (
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Pilih Bulan</label>
              <select
                value={selectedPeriode}
                onChange={(e) => setSelectedPeriode(e.target.value)}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                {availablePeriods.map((p) => (
                  <option key={p} value={p}>
                    {p}
                  </option>
                ))}
              </select>
            </div>
          )}

          {scope === 'tahunan' && (
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">Pilih Tahun</label>
              <select
                value={selectedYear}
                onChange={(e) => setSelectedYear(e.target.value)}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                {availableYears.map((y) => (
                  <option key={y} value={y}>
                    {y === 'Tanpa Tahun' ? y : `Tahun ${y}`}
                  </option>
                ))}
              </select>
            </div>
          )}

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">Jenis</label>
            <select
              value={filterKind}
              onChange={(e) => setFilterKind(e.target.value as 'all' | CashKind)}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
            >
              <option value="all">Semua Jenis</option>
              <option value="pemasukan">Pemasukan Saja</option>
              <option value="pengeluaran">Pengeluaran Saja</option>
            </select>
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">Kategori</label>
            <select
              value={filterCategory}
              onChange={(e) => setFilterCategory(e.target.value)}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
            >
              <option value="ALL">Semua Kategori</option>
              {categoryOptions.map((cat) => (
                <option key={cat} value={cat}>
                  {cat}
                </option>
              ))}
            </select>
          </div>

          <div className={scope === 'all' ? 'lg:col-span-2' : ''}>
            <label className="block text-xs font-medium text-slate-700 mb-1">Cari</label>
            <div className="relative">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Cari keterangan atau kategori..."
                className="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              />
            </div>
          </div>
        </div>
      </div>

      {/* Printable Report Body */}
      <div className="print-container bg-white border border-slate-200 rounded-xl p-6 sm:p-8 space-y-6">
        {/* Official Header */}
        <div className="border-b-2 border-slate-900 pb-4 flex flex-wrap items-start justify-between gap-4">
          <div className="flex items-center gap-3">
            <img
              src="/assets/aistudio/LOGO_a3373046.png"
              alt="Logo Tirta Katu"
              className="w-12 h-12 object-contain shrink-0"
            />
            <div>
              <p className="text-xs font-semibold text-sky-700 uppercase tracking-wider">
                Rekap Kas Pemasukan &amp; Pengeluaran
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
            <p className="text-sm font-bold text-slate-900">{scopeLabel}</p>
            <p className="font-mono tabular-nums text-slate-600">
              {totals.countIn} pemasukan · {totals.countOut} pengeluaran
            </p>
          </div>
        </div>

        {/* KPI Strip */}
        <section className="bg-slate-200 border border-slate-200 rounded-xl overflow-hidden grid grid-cols-2 lg:grid-cols-4 gap-px print-break-inside-avoid">
          <div className="bg-white p-4">
            <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
              <TrendingUp className="w-3.5 h-3.5 text-emerald-600" />
              <span>Total Pemasukan</span>
            </div>
            <p className="text-xl font-bold font-mono tabular-nums text-emerald-700 mt-1.5">
              {formatRupiah(totals.pemasukan)}
            </p>
            <p className="text-xs text-slate-500 mt-1">{totals.countIn} transaksi diinput</p>
          </div>

          <div className="bg-white p-4">
            <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
              <TrendingDown className="w-3.5 h-3.5 text-rose-600" />
              <span>Total Pengeluaran</span>
            </div>
            <p className="text-xl font-bold font-mono tabular-nums text-rose-700 mt-1.5">
              {formatRupiah(totals.pengeluaran)}
            </p>
            <p className="text-xs text-slate-500 mt-1">{totals.countOut} transaksi diinput</p>
          </div>

          <div className="bg-white p-4">
            <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
              <Wallet className="w-3.5 h-3.5 text-sky-700" />
              <span>Saldo Kas Bersih</span>
            </div>
            <p
              className={`text-xl font-bold font-mono tabular-nums mt-1.5 ${
                totals.saldo >= 0 ? 'text-sky-700' : 'text-rose-700'
              }`}
            >
              {formatRupiah(totals.saldo)}
            </p>
            <p className="text-xs text-slate-500 mt-1">Pemasukan − Pengeluaran</p>
          </div>

          <div className="bg-white p-4">
            <div className="flex items-center gap-1.5 text-xs font-medium text-slate-500">
              <Droplets className="w-3.5 h-3.5 text-sky-600" />
              <span>Ref. Tagihan Air Lunas</span>
            </div>
            <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
              {formatRupiah(paidWaterBillTotal)}
            </p>
            <p className="text-xs text-slate-500 mt-1">Dari DATA2025 ({scopeLabel})</p>
          </div>
        </section>

        {filteredTransactions.length === 0 ? (
          <div className="border border-dashed border-slate-300 rounded-xl p-10 text-center">
            <p className="text-sm font-medium text-slate-900">
              Belum ada catatan pemasukan atau pengeluaran pada filter ini.
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Klik tombol <strong>Input Pemasukan</strong> atau <strong>Input Pengeluaran</strong> di atas untuk mulai mencatat.
            </p>
          </div>
        ) : (
          <>
            {/* Summary Tables: Per Kategori & Per Bulan */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 print-break-inside-avoid">
              <section>
                <h3 className="text-sm font-bold text-slate-900 mb-2">Rekap per Kategori</h3>
                <div className="overflow-x-auto border border-slate-300 rounded-lg">
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-slate-100 text-slate-900">
                        <th className="border-b border-slate-300 px-3 py-2 text-left font-semibold">
                          Jenis
                        </th>
                        <th className="border-b border-slate-300 px-3 py-2 text-left font-semibold">
                          Kategori
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Jml
                        </th>
                        <th className="border-b border-slate-300 px-3 py-2 text-right font-semibold">
                          Total
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {byCategory.map((c) => (
                        <tr key={`${c.jenis}-${c.kategori}`} className="hover:bg-slate-50">
                          <td className="border-b border-slate-200 px-3 py-2">
                            <span
                              className={`font-semibold ${
                                c.jenis === 'pemasukan' ? 'text-emerald-700' : 'text-rose-700'
                              }`}
                            >
                              {c.jenis === 'pemasukan' ? 'Masuk' : 'Keluar'}
                            </span>
                          </td>
                          <td className="border-b border-slate-200 px-3 py-2 font-medium text-slate-900">
                            {c.kategori}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums">
                            {c.count}
                          </td>
                          <td className="border-b border-slate-200 px-3 py-2 text-right font-mono tabular-nums font-semibold">
                            {formatRupiah(c.total)}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </section>

              <section>
                <h3 className="text-sm font-bold text-slate-900 mb-2">Rekap per Bulan</h3>
                <div className="overflow-x-auto border border-slate-300 rounded-lg">
                  <table className="w-full text-xs border-collapse">
                    <thead>
                      <tr className="bg-slate-100 text-slate-900">
                        <th className="border-b border-slate-300 px-3 py-2 text-left font-semibold">
                          Periode
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Pemasukan
                        </th>
                        <th className="border-b border-slate-300 px-2.5 py-2 text-right font-semibold">
                          Pengeluaran
                        </th>
                        <th className="border-b border-slate-300 px-3 py-2 text-right font-semibold">
                          Saldo
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {byMonth.map((m) => {
                        const net = m.pemasukan - m.pengeluaran;
                        return (
                          <tr key={m.periode} className="hover:bg-slate-50">
                            <td className="border-b border-slate-200 px-3 py-2 font-medium text-slate-900">
                              {m.periode}
                            </td>
                            <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-emerald-700">
                              {formatRupiah(m.pemasukan)}
                            </td>
                            <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums text-rose-700">
                              {formatRupiah(m.pengeluaran)}
                            </td>
                            <td
                              className={`border-b border-slate-200 px-3 py-2 text-right font-mono tabular-nums font-semibold ${
                                net >= 0 ? 'text-sky-700' : 'text-rose-700'
                              }`}
                            >
                              {formatRupiah(net)}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                    <tfoot>
                      <tr className="bg-slate-50 font-bold text-slate-900">
                        <td className="px-3 py-2">TOTAL</td>
                        <td className="px-2.5 py-2 text-right font-mono tabular-nums text-emerald-700">
                          {formatRupiah(totals.pemasukan)}
                        </td>
                        <td className="px-2.5 py-2 text-right font-mono tabular-nums text-rose-700">
                          {formatRupiah(totals.pengeluaran)}
                        </td>
                        <td
                          className={`px-3 py-2 text-right font-mono tabular-nums ${
                            totals.saldo >= 0 ? 'text-sky-700' : 'text-rose-700'
                          }`}
                        >
                          {formatRupiah(totals.saldo)}
                        </td>
                      </tr>
                    </tfoot>
                  </table>
                </div>
              </section>
            </div>

            {/* Transaction Ledger Table */}
            <section>
              <h3 className="text-sm font-bold text-slate-900 mb-2">
                Daftar Transaksi ({filteredTransactions.length} data)
              </h3>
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
                    {filteredTransactions.map((tx) => {
                      const qtyVal = tx.qty && tx.qty > 0 ? tx.qty : 1;
                      const hargaVal =
                        tx.hargaSatuan !== undefined && tx.hargaSatuan >= 0
                          ? tx.hargaSatuan
                          : Math.round(tx.jumlah / qtyVal);
                      return (
                        <tr key={tx.id} className="hover:bg-slate-50 print-break-inside-avoid">
                          <td className="border-b border-slate-200 px-2.5 py-2 font-mono tabular-nums whitespace-nowrap">
                            {formatDateId(tx.tanggal)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-slate-900 font-medium">
                            {tx.keterangan}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                            {formatAngka(qtyVal)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums whitespace-nowrap">
                            {formatRupiah(hargaVal)}
                          </td>
                          <td
                            className={`border-b border-slate-200 px-2.5 py-2 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                              tx.jenis === 'pemasukan' ? 'text-emerald-700' : 'text-rose-700'
                            }`}
                          >
                            {tx.jenis === 'pemasukan' ? '+' : '-'} {formatRupiah(tx.jumlah)}
                          </td>
                          <td className="border-b border-slate-200 px-2.5 py-2 text-slate-700 whitespace-nowrap">
                            <span className="font-medium text-slate-900">{tx.kategori}</span>
                            <span
                              className={`ml-1.5 text-[10px] font-semibold ${
                                tx.jenis === 'pemasukan' ? 'text-emerald-700' : 'text-rose-700'
                              }`}
                            >
                              ({tx.jenis === 'pemasukan' ? 'Masuk' : 'Keluar'})
                            </span>
                          </td>
                          <td className="no-print border-b border-slate-200 px-2 py-1.5 text-center">
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => openEditForm(tx)}
                                title={tx.jenis === 'pemasukan' ? 'Edit pemasukan' : 'Edit pengeluaran'}
                                aria-label={tx.jenis === 'pemasukan' ? 'Edit pemasukan' : 'Edit pengeluaran'}
                                className="p-1.5 text-slate-500 hover:text-sky-700 hover:bg-sky-50 rounded transition-colors"
                              >
                                <Pencil className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setDeleteTarget(tx)}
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
            </section>
          </>
        )}

        {/* Signature footer */}
        <div className="pt-6 border-t border-slate-200 flex flex-wrap items-end justify-between gap-6 text-xs text-slate-700 print-break-inside-avoid">
          <p className="text-[11px] text-slate-500">
            Dicetak dari {settings.namaInstansi} · Rekap Kas {scopeLabel}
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

      {/* Delete confirmation modal */}
      {deleteTarget && (
        <div className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4">
          <div className="bg-white rounded-xl border border-slate-200 max-w-sm w-full p-5 space-y-4 shadow-lg">
            <h3 className="text-base font-bold text-slate-900">Hapus Transaksi Kas?</h3>
            <p className="text-sm text-slate-600">
              Transaksi <strong>{deleteTarget.keterangan}</strong> sebesar{' '}
              <strong className="font-mono">{formatRupiah(deleteTarget.jumlah)}</strong> akan
              dihapus permanen dari database.
            </p>
            <div className="flex items-center justify-end gap-2">
              <button
                type="button"
                disabled={deleting}
                onClick={() => setDeleteTarget(null)}
                className="px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={deleting}
                onClick={handleConfirmDelete}
                className="px-3.5 py-2 text-sm font-semibold text-white bg-rose-700 rounded-lg hover:bg-rose-800 disabled:opacity-50"
              >
                {deleting ? 'Menghapus...' : 'Hapus'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
