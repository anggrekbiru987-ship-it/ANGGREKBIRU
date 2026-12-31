import { useEffect, useState } from 'react';
import { Plus, Trash2, Save, CheckCircle2 } from 'lucide-react';
import {
  FIELD_LIMITS,
  type TarifGolonganItem,
  type UtilitySettings,
} from '../types';
import { parseLooseNumber } from '../utils/terbilang';

interface SettingsViewProps {
  settings: UtilitySettings;
  onSave: (next: Omit<UtilitySettings, 'ownerId' | 'updatedAt'>) => Promise<void>;
}

export function SettingsView({ settings, onSave }: SettingsViewProps) {
  const [namaInstansi, setNamaInstansi] = useState(settings.namaInstansi);
  const [alamatKantor, setAlamatKantor] = useState(settings.alamatKantor);
  const [telepon, setTelepon] = useState(settings.telepon);
  const [kota, setKota] = useState(settings.kota);
  const [namaPetugas, setNamaPetugas] = useState(settings.namaPetugas);
  const [catatanStruk, setCatatanStruk] = useState(settings.catatanStruk);
  const [catatanStruk2, setCatatanStruk2] = useState(settings.catatanStruk2);
  const [periodeAktif, setPeriodeAktif] = useState(settings.periodeAktif);
  const [defaultLampu, setDefaultLampu] = useState(String(settings.defaultLampu));
  const [defaultAdmin, setDefaultAdmin] = useState(String(settings.defaultAdmin));
  const [tarifList, setTarifList] = useState<TarifGolonganItem[]>(settings.tarifGolongan);
  const [saving, setSaving] = useState(false);
  const [savedMsg, setSavedMsg] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    setNamaInstansi(settings.namaInstansi);
    setAlamatKantor(settings.alamatKantor);
    setTelepon(settings.telepon);
    setKota(settings.kota);
    setNamaPetugas(settings.namaPetugas);
    setCatatanStruk(settings.catatanStruk);
    setCatatanStruk2(settings.catatanStruk2);
    setPeriodeAktif(settings.periodeAktif);
    setDefaultLampu(String(settings.defaultLampu));
    setDefaultAdmin(String(settings.defaultAdmin));
    setTarifList(settings.tarifGolongan);
  }, [settings]);

  const handleAddTarif = () => {
    if (tarifList.length >= FIELD_LIMITS.maxTarifItems) return;
    setTarifList((prev) => [...prev, { gol: '', label: '', tarif: 2500 }]);
  };

  const handleRemoveTarif = (idx: number) => {
    setTarifList((prev) => prev.filter((_, i) => i !== idx));
  };

  const handleTarifChange = (
    idx: number,
    key: keyof TarifGolonganItem,
    value: string
  ) => {
    setTarifList((prev) =>
      prev.map((item, i) => {
        if (i !== idx) return item;
        if (key === 'tarif') {
          return { ...item, tarif: parseLooseNumber(value) ?? 0 };
        }
        return { ...item, [key]: value };
      })
    );
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setSavedMsg(false);
    if (!namaInstansi.trim()) {
      setError('Nama pengelola / instansi wajib diisi.');
      return;
    }
    setSaving(true);
    try {
      await onSave({
        namaInstansi: namaInstansi.trim(),
        alamatKantor: alamatKantor.trim(),
        telepon: telepon.trim(),
        kota: kota.trim(),
        namaPetugas: namaPetugas.trim(),
        catatanStruk: catatanStruk.trim(),
        catatanStruk2: catatanStruk2.trim(),
        periodeAktif: periodeAktif.trim() || 'Januari 2025',
        tarifGolongan: tarifList.filter((t) => t.gol.trim() !== ''),
        defaultLampu: parseLooseNumber(defaultLampu) ?? 0,
        defaultAdmin: parseLooseNumber(defaultAdmin) ?? 0,
      });
      setSavedMsg(true);
      setTimeout(() => setSavedMsg(false), 3500);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal menyimpan pengaturan.');
    } finally {
      setSaving(false);
    }
  };

  return (
    <form onSubmit={handleSubmit} className="max-w-4xl space-y-8">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">Pengaturan</h1>
          <p className="text-sm text-slate-600 mt-1">
            Atur identitas pengelola air untuk header struk, lembar kontrol meteran, dan tarif default golongan.
          </p>
        </div>
        <button
          type="submit"
          disabled={saving}
          className="inline-flex items-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-60 transition-colors whitespace-nowrap"
        >
          <Save className="w-4 h-4" />
          {saving ? 'Menyimpan...' : 'Simpan Pengaturan'}
        </button>
      </div>

      {error && (
        <div className="p-3.5 rounded-lg bg-red-50 border border-red-200 text-sm text-red-700">
          {error}
        </div>
      )}

      {savedMsg && (
        <div className="flex items-center gap-2 p-3.5 rounded-lg bg-emerald-50 border border-emerald-200 text-sm text-emerald-800">
          <CheckCircle2 className="w-4 h-4 shrink-0" />
          <span>Pengaturan berhasil disimpan ke database.</span>
        </div>
      )}

      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="border-b border-slate-200 pb-3">
          <h2 className="text-base font-semibold text-slate-900">Identitas Pengelola & Kop Struk</h2>
          <p className="text-xs text-slate-500 mt-0.5">
            Tampil otomatis pada bagian atas struk tagihan dan preview lembar kontrol meteran.
          </p>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <div className="sm:col-span-2">
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              Nama Unit / Pengelola Air <span className="text-red-600">*</span>
            </label>
            <input
              type="text"
              value={namaInstansi}
              onChange={(e) => setNamaInstansi(e.target.value)}
              maxLength={FIELD_LIMITS.namaInstansi}
              required
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          <div className="sm:col-span-2">
            <label className="block text-xs font-medium text-slate-700 mb-1.5">Alamat Kantor</label>
            <input
              type="text"
              value={alamatKantor}
              onChange={(e) => setAlamatKantor(e.target.value)}
              maxLength={FIELD_LIMITS.alamatKantor}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">No. Telepon / WA</label>
            <input
              type="text"
              value={telepon}
              onChange={(e) => setTelepon(e.target.value)}
              maxLength={FIELD_LIMITS.telepon}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">Kota / Desa</label>
            <input
              type="text"
              value={kota}
              onChange={(e) => setKota(e.target.value)}
              maxLength={FIELD_LIMITS.kota}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">Nama Petugas / Bendahara</label>
            <input
              type="text"
              value={namaPetugas}
              onChange={(e) => setNamaPetugas(e.target.value)}
              maxLength={FIELD_LIMITS.namaPetugas}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">Periode Aktif Default</label>
            <input
              type="text"
              value={periodeAktif}
              onChange={(e) => setPeriodeAktif(e.target.value)}
              maxLength={FIELD_LIMITS.periode}
              placeholder="Januari 2025"
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          <div className="sm:col-span-2">
            <label className="block text-xs font-medium text-slate-700 mb-1.5">Catatan 1 (Struk)</label>
            <textarea
              rows={2}
              value={catatanStruk}
              onChange={(e) => setCatatanStruk(e.target.value)}
              maxLength={FIELD_LIMITS.catatanStruk}
              placeholder="Contoh: Mohon lakukan pembayaran paling lambat tanggal 20 setiap bulan."
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>

          <div className="sm:col-span-2">
            <label className="block text-xs font-medium text-slate-700 mb-1.5">Catatan 2 (Struk)</label>
            <textarea
              rows={2}
              value={catatanStruk2}
              onChange={(e) => setCatatanStruk2(e.target.value)}
              maxLength={FIELD_LIMITS.catatanStruk2}
              placeholder="Contoh: Simpan struk ini sebagai bukti sah pembayaran."
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
            <p className="text-[11px] text-slate-500 mt-1">
              Jika kedua catatan diisi, keduanya tampil bernomor (1 dan 2) di bagian bawah struk.
            </p>
          </div>
        </div>
      </section>

      <section className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-3">
          <div>
            <h2 className="text-base font-semibold text-slate-900">Tarif Default & Biaya Tetap</h2>
            <p className="text-xs text-slate-500 mt-0.5">
              Digunakan otomatis saat menambah pelanggan baru atau memilih golongan.
            </p>
          </div>
          <button
            type="button"
            onClick={handleAddTarif}
            disabled={tarifList.length >= FIELD_LIMITS.maxTarifItems}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-sky-700 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 disabled:opacity-50 transition-colors whitespace-nowrap"
          >
            <Plus className="w-3.5 h-3.5" />
            Tambah Golongan
          </button>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 pb-4 border-b border-slate-200">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              Iuran Lampu Default (Rp)
            </label>
            <input
              type="number"
              min="0"
              value={defaultLampu}
              onChange={(e) => setDefaultLampu(e.target.value)}
              className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              Biaya Admin Default (Rp)
            </label>
            <input
              type="number"
              min="0"
              value={defaultAdmin}
              onChange={(e) => setDefaultAdmin(e.target.value)}
              className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 focus:ring-2 focus:ring-sky-700/15"
            />
          </div>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-sm">
            <thead>
              <tr className="border-b border-slate-200 text-left text-xs font-medium text-slate-500">
                <th className="py-2 pr-3 w-28">Kode Gol</th>
                <th className="py-2 px-3">Keterangan</th>
                <th className="py-2 px-3 w-40 text-right">Tarif / m³ (Rp)</th>
                <th className="py-2 pl-3 w-12" aria-label="Hapus"></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {tarifList.map((item, idx) => (
                <tr key={idx}>
                  <td className="py-2 pr-3">
                    <input
                      type="text"
                      value={item.gol}
                      onChange={(e) => handleTarifChange(idx, 'gol', e.target.value)}
                      maxLength={FIELD_LIMITS.gol}
                      placeholder="R1"
                      className="w-full px-2.5 py-1.5 text-sm font-mono bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                    />
                  </td>
                  <td className="py-2 px-3">
                    <input
                      type="text"
                      value={item.label}
                      onChange={(e) => handleTarifChange(idx, 'label', e.target.value)}
                      maxLength={80}
                      placeholder="Rumah Tangga"
                      className="w-full px-2.5 py-1.5 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                    />
                  </td>
                  <td className="py-2 px-3">
                    <input
                      type="number"
                      min="0"
                      value={item.tarif}
                      onChange={(e) => handleTarifChange(idx, 'tarif', e.target.value)}
                      className="w-full px-2.5 py-1.5 text-sm font-mono tabular-nums text-right bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                    />
                  </td>
                  <td className="py-2 pl-3 text-right">
                    <button
                      type="button"
                      onClick={() => handleRemoveTarif(idx)}
                      aria-label="Hapus golongan"
                      className="p-1.5 text-slate-400 hover:text-red-600 rounded-md transition-colors"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </td>
                </tr>
              ))}
              {tarifList.length === 0 && (
                <tr>
                  <td colSpan={4} className="py-6 text-center text-xs text-slate-500">
                    Belum ada golongan tarif. Klik &ldquo;Tambah Golongan&rdquo; untuk menambahkan.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>
    </form>
  );
}
