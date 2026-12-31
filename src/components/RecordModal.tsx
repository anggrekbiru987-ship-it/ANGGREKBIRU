import { useEffect, useMemo, useState } from 'react';
import { X } from 'lucide-react';
import {
  FIELD_LIMITS,
  type StatusBayar,
  type UtilitySettings,
  type WaterMeterInput,
  type WaterMeterRecord,
} from '../types';
import { formatAngka, formatRupiah, hitungTagihan, parseLooseNumber } from '../utils/terbilang';

interface RecordModalProps {
  open: boolean;
  mode: 'create' | 'edit';
  initialRecord?: WaterMeterRecord | null;
  settings: UtilitySettings;
  suggestedNo: string;
  defaultPeriode: string;
  onClose: () => void;
  onSave: (input: WaterMeterInput, recordId?: string) => Promise<void>;
}

export function RecordModal({
  open,
  mode,
  initialRecord,
  settings,
  suggestedNo,
  defaultPeriode,
  onClose,
  onSave,
}: RecordModalProps) {
  const [no, setNo] = useState('');
  const [nama, setNama] = useState('');
  const [alamat, setAlamat] = useState('');
  const [meterAwal, setMeterAwal] = useState('0');
  const [meterAkhir, setMeterAkhir] = useState('');
  const [gol, setGol] = useState('R1');
  const [tarif, setTarif] = useState('2500');
  const [lampu, setLampu] = useState('5000');
  const [admin, setAdmin] = useState('3000');
  const [tunggakan, setTunggakan] = useState('0');
  const [statusBayar, setStatusBayar] = useState<StatusBayar>('belum');
  const [periode, setPeriode] = useState('');
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!open) return;
    setError(null);
    if (mode === 'edit' && initialRecord) {
      setNo(initialRecord.no);
      setNama(initialRecord.nama);
      setAlamat(initialRecord.alamat);
      setMeterAwal(String(initialRecord.meterAwal));
      setMeterAkhir(initialRecord.meterAkhir === null ? '' : String(initialRecord.meterAkhir));
      setGol(initialRecord.gol || 'R1');
      setTarif(String(initialRecord.tarif));
      setLampu(String(initialRecord.lampu));
      setAdmin(String(initialRecord.admin));
      setTunggakan(String(initialRecord.tunggakan ?? 0));
      setStatusBayar(initialRecord.statusBayar === 'lunas' ? 'lunas' : 'belum');
      setPeriode(initialRecord.periode);
    } else {
      const firstGol = settings.tarifGolongan[0];
      setNo(suggestedNo);
      setNama('');
      setAlamat('');
      setMeterAwal('0');
      setMeterAkhir('');
      setGol(firstGol?.gol ?? 'R1');
      setTarif(String(firstGol?.tarif ?? 2500));
      setLampu(String(settings.defaultLampu));
      setAdmin(String(settings.defaultAdmin));
      setTunggakan('0');
      setStatusBayar('belum');
      setPeriode(defaultPeriode || settings.periodeAktif);
    }
  }, [open, mode, initialRecord, suggestedNo, defaultPeriode, settings]);

  const parsedAwal = parseLooseNumber(meterAwal) ?? 0;
  const parsedAkhir = meterAkhir.trim() === '' ? null : parseLooseNumber(meterAkhir);
  const parsedTarif = parseLooseNumber(tarif) ?? 0;
  const parsedLampu = parseLooseNumber(lampu) ?? 0;
  const parsedAdmin = parseLooseNumber(admin) ?? 0;
  const parsedTunggakan = parseLooseNumber(tunggakan) ?? 0;

  const previewCalc = useMemo(
    () =>
      hitungTagihan({
        meterAwal: parsedAwal,
        meterAkhir: parsedAkhir,
        tarif: parsedTarif,
        lampu: parsedLampu,
        admin: parsedAdmin,
        tunggakan: parsedTunggakan,
      }),
    [parsedAwal, parsedAkhir, parsedTarif, parsedLampu, parsedAdmin, parsedTunggakan]
  );

  const meterWarning =
    parsedAkhir !== null && parsedAkhir < parsedAwal
      ? 'Meter akhir lebih kecil dari meter awal — pemakaian akan dihitung 0 m³.'
      : null;

  if (!open) return null;

  const handleGolChange = (newGol: string) => {
    setGol(newGol);
    const matched = settings.tarifGolongan.find(
      (t) => t.gol.toLowerCase() === newGol.trim().toLowerCase()
    );
    if (matched) {
      setTarif(String(matched.tarif));
    }
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    if (!no.trim()) {
      setError('Kolom No wajib diisi.');
      return;
    }
    if (!nama.trim()) {
      setError('Kolom Nama pelanggan wajib diisi.');
      return;
    }
    if (!periode.trim()) {
      setError('Kolom Periode wajib diisi.');
      return;
    }
    if (parsedAkhir !== null && parsedAkhir < 0) {
      setError('Meter akhir tidak boleh negatif.');
      return;
    }
    if (parsedAwal < 0) {
      setError('Meter awal tidak boleh negatif.');
      return;
    }
    if (parsedTunggakan < 0) {
      setError('Tunggakan tidak boleh negatif.');
      return;
    }

    setSaving(true);
    try {
      await onSave(
        {
          no: no.trim(),
          nama: nama.trim(),
          alamat: alamat.trim(),
          meterAwal: parsedAwal,
          meterAkhir: parsedAkhir,
          gol: gol.trim() || 'R1',
          tarif: parsedTarif,
          lampu: parsedLampu,
          admin: parsedAdmin,
          tunggakan: parsedTunggakan,
          statusBayar,
          periode: periode.trim(),
        },
        mode === 'edit' ? initialRecord?.id : undefined
      );
      onClose();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal menyimpan data.');
    } finally {
      setSaving(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4 overflow-y-auto"
      role="dialog"
      aria-modal="true"
      aria-labelledby="record-modal-title"
    >
      <div className="bg-white border border-slate-200 rounded-xl w-full max-w-2xl my-auto">
        <div className="flex items-center justify-between px-6 py-4 border-b border-slate-200">
          <div>
            <h2 id="record-modal-title" className="text-base font-semibold text-slate-900">
              {mode === 'edit' ? 'Edit Data Pelanggan' : 'Tambah Catatan Meter Air'}
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Koleksi <span className="font-mono">DATA2025</span> · Pemakaian, Tagihan, dan Terbilang dihitung otomatis.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Tutup dialog"
            className="p-2 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-lg transition-colors"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-6 space-y-5">
          {error && (
            <div className="p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700">
              {error}
            </div>
          )}

          <div className="grid grid-cols-1 sm:grid-cols-12 gap-4">
            <div className="sm:col-span-3">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                No <span className="text-red-600">*</span>
              </label>
              <input
                type="text"
                value={no}
                onChange={(e) => setNo(e.target.value)}
                maxLength={FIELD_LIMITS.no}
                required
                placeholder="001"
                className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div className="sm:col-span-5">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Nama Pelanggan <span className="text-red-600">*</span>
              </label>
              <input
                type="text"
                value={nama}
                onChange={(e) => setNama(e.target.value)}
                maxLength={FIELD_LIMITS.nama}
                required
                placeholder="Ahmad Suryadi"
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div className="sm:col-span-4">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Periode <span className="text-red-600">*</span>
              </label>
              <input
                type="text"
                value={periode}
                onChange={(e) => setPeriode(e.target.value)}
                maxLength={FIELD_LIMITS.periode}
                required
                placeholder="Januari 2025"
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div className="sm:col-span-8">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Alamat</label>
              <input
                type="text"
                value={alamat}
                onChange={(e) => setAlamat(e.target.value)}
                maxLength={FIELD_LIMITS.alamat}
                placeholder="RT 01 / RW 01 No. 04"
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div className="sm:col-span-4">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Golongan (Gol)</label>
              <input
                type="text"
                list="golongan-options"
                value={gol}
                onChange={(e) => handleGolChange(e.target.value)}
                maxLength={FIELD_LIMITS.gol}
                placeholder="R1"
                className="w-full px-3 py-2 text-sm font-mono bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
              <datalist id="golongan-options">
                {settings.tarifGolongan.map((item) => (
                  <option key={item.gol} value={item.gol}>
                    {item.label} ({formatRupiah(item.tarif)}/m³)
                  </option>
                ))}
              </datalist>
            </div>
          </div>

          <div className="border-t border-slate-200 pt-4 grid grid-cols-2 sm:grid-cols-5 gap-4">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Meter Awal</label>
              <input
                type="number"
                min="0"
                step="any"
                value={meterAwal}
                onChange={(e) => setMeterAwal(e.target.value)}
                className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Meter Akhir
              </label>
              <input
                type="number"
                min="0"
                step="any"
                value={meterAkhir}
                onChange={(e) => setMeterAkhir(e.target.value)}
                placeholder="Kosong"
                className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Tarif / m³</label>
              <input
                type="number"
                min="0"
                step="any"
                value={tarif}
                onChange={(e) => setTarif(e.target.value)}
                className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Lampu (Rp)</label>
              <input
                type="number"
                min="0"
                step="any"
                value={lampu}
                onChange={(e) => setLampu(e.target.value)}
                className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div className="col-span-2 sm:col-span-1">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Admin (Rp)</label>
              <input
                type="number"
                min="0"
                step="any"
                value={admin}
                onChange={(e) => setAdmin(e.target.value)}
                className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Tunggakan Bulan Lalu (Rp)
              </label>
              <input
                type="number"
                min="0"
                step="any"
                value={tunggakan}
                onChange={(e) => setTunggakan(e.target.value)}
                placeholder="0"
                className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Status Pembayaran Bulan Ini
              </label>
              <select
                value={statusBayar}
                onChange={(e) => setStatusBayar(e.target.value as StatusBayar)}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
              >
                <option value="belum">Belum Lunas</option>
                <option value="lunas">Lunas</option>
              </select>
            </div>
          </div>

          {meterWarning && (
            <p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">
              {meterWarning}
            </p>
          )}

          {/* Live Calculation Summary */}
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-4">
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-4 pb-3 border-b border-slate-200">
              <div>
                <p className="text-xs text-slate-500">Pemakaian</p>
                <p className="text-base font-semibold font-mono tabular-nums text-slate-900 mt-0.5">
                  {parsedAkhir === null ? '—' : `${formatAngka(previewCalc.pemakaian)} m³`}
                </p>
              </div>
              <div>
                <p className="text-xs text-slate-500">Tagihan Bulan Ini</p>
                <p className="text-base font-semibold font-mono tabular-nums text-slate-900 mt-0.5">
                  {parsedAkhir === null ? '—' : formatRupiah(previewCalc.tagihan)}
                </p>
              </div>
              <div>
                <p className="text-xs text-slate-500">Tunggakan</p>
                <p className={`text-base font-semibold font-mono tabular-nums mt-0.5 ${parsedTunggakan > 0 ? 'text-red-700' : 'text-slate-900'}`}>
                  {formatRupiah(parsedTunggakan)}
                </p>
              </div>
              <div className="text-right">
                <p className="text-xs text-slate-500">Total Bayar</p>
                <p className="text-lg font-bold font-mono tabular-nums text-sky-700 mt-0.5">
                  {parsedAkhir === null && parsedTunggakan === 0
                    ? 'Belum dicatat'
                    : formatRupiah(previewCalc.totalBayar)}
                </p>
              </div>
            </div>
            <div className="pt-2.5 flex items-baseline gap-2 text-xs">
              <span className="text-slate-500 shrink-0">Terbilang:</span>
              <span className="text-slate-800 italic">
                {parsedAkhir === null && parsedTunggakan === 0
                  ? 'Kosongkan meter akhir jika pelanggan belum dicatat.'
                  : previewCalc.terbilang || 'Nol Rupiah'}
              </span>
            </div>
          </div>

          <div className="flex items-center justify-end gap-3 pt-2">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              Batal
            </button>
            <button
              type="submit"
              disabled={saving}
              className="px-5 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-60 transition-colors whitespace-nowrap"
            >
              {saving ? 'Menyimpan...' : mode === 'edit' ? 'Simpan Perubahan' : 'Simpan ke DATA2025'}
            </button>
          </div>
        </form>
      </div>
    </div>
  );
}
