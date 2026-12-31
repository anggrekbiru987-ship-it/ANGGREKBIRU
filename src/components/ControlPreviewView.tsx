import { useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Printer,
  Download,
  CalendarPlus,
  CheckCircle2,
  AlertCircle,
  PencilLine,
  FileText,
  ChevronLeft,
  ChevronRight,
} from 'lucide-react';
import type { UtilitySettings, WaterMeterInput, WaterMeterRecord } from '../types';
import {
  formatAngka,
  formatRupiah,
  hitungTagihan,
  parseLooseNumber,
  sortByNo,
  suggestNextPeriod,
} from '../utils/terbilang';

interface ControlPreviewViewProps {
  records: WaterMeterRecord[];
  periods: string[];
  settings: UtilitySettings;
  onSaveNewPeriod: (
    inputs: WaterMeterInput[],
    onProgress: (done: number, total: number) => void
  ) => Promise<number>;
}

export function ControlPreviewView({
  records,
  periods,
  settings,
  onSaveNewPeriod,
}: ControlPreviewViewProps) {
  const [sourcePeriod, setSourcePeriod] = useState<string>(periods[0] ?? settings.periodeAktif);
  const [targetPeriod, setTargetPeriod] = useState<string>(
    suggestNextPeriod(periods[0] ?? settings.periodeAktif)
  );
  const [selectedAlamat, setSelectedAlamat] = useState<string>('ALL');
  const [viewMode, setViewMode] = useState<'print_sheet' | 'quick_input'>('print_sheet');
  const [draftAkhir, setDraftAkhir] = useState<Record<string, string>>({});
  const [includeTarifCols, setIncludeTarifCols] = useState<boolean>(false);
  const [carryArrears, setCarryArrears] = useState<boolean>(true);
  const [rowsPerPage, setRowsPerPage] = useState<number>(25);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [showAllPages, setShowAllPages] = useState<boolean>(true);
  const [saving, setSaving] = useState(false);
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [message, setMessage] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (periods.length > 0 && !periods.includes(sourcePeriod)) {
      setSourcePeriod(periods[0]);
      setTargetPeriod(suggestNextPeriod(periods[0]));
      setSelectedAlamat('ALL');
    }
  }, [periods, sourcePeriod]);

  const handleSourcePeriodChange = (p: string) => {
    setSourcePeriod(p);
    setTargetPeriod(suggestNextPeriod(p));
    setSelectedAlamat('ALL');
    setDraftAkhir({});
    setCurrentPage(1);
    setMessage(null);
    setError(null);
  };

  const periodRecords = useMemo(
    () => records.filter((r) => r.periode === sourcePeriod).sort(sortByNo),
    [records, sourcePeriod]
  );

  const { alamatOptions, hasEmptyAlamat } = useMemo(() => {
    const counts = new Map<string, number>();
    let emptyCount = 0;
    for (const r of periodRecords) {
      const addr = (r.alamat ?? '').trim();
      if (!addr) {
        emptyCount += 1;
      } else {
        counts.set(addr, (counts.get(addr) ?? 0) + 1);
      }
    }
    const sorted = Array.from(counts.entries()).sort((a, b) =>
      a[0].localeCompare(b[0], 'id', { numeric: true })
    );
    return { alamatOptions: sorted, hasEmptyAlamat: emptyCount };
  }, [periodRecords]);

  useEffect(() => {
    if (
      selectedAlamat !== 'ALL' &&
      selectedAlamat !== '__EMPTY__' &&
      !alamatOptions.some(([addr]) => addr === selectedAlamat)
    ) {
      setSelectedAlamat('ALL');
    }
  }, [alamatOptions, selectedAlamat]);

  // Baris kontrol: Meter Awal = Meter Akhir sumber, Meter Akhir dikosongkan, data pelanggan tetap ada!
  const controlRows = useMemo(() => {
    const filtered = periodRecords.filter((r) => {
      if (selectedAlamat === 'ALL') return true;
      const addr = (r.alamat ?? '').trim();
      if (selectedAlamat === '__EMPTY__') return addr === '';
      return addr === selectedAlamat;
    });

    return filtered.map((rec) => {
      const meterAwalBaru = rec.meterAkhir !== null ? rec.meterAkhir : rec.meterAwal;
      const usedFallback = rec.meterAkhir === null;
      const tunggakanBaru =
        carryArrears && rec.statusBayar !== 'lunas'
          ? Math.round((rec.tagihan ?? 0) + (rec.tunggakan ?? 0))
          : 0;
      const draftStr = draftAkhir[rec.id] ?? '';
      const meterAkhirBaru = draftStr.trim() === '' ? null : parseLooseNumber(draftStr);
      const calc = hitungTagihan({
        meterAwal: meterAwalBaru,
        meterAkhir: meterAkhirBaru,
        tarif: rec.tarif,
        lampu: rec.lampu,
        admin: rec.admin,
        tunggakan: tunggakanBaru,
      });

      return {
        source: rec,
        no: rec.no,
        nama: rec.nama,
        alamat: rec.alamat,
        gol: rec.gol,
        tarif: rec.tarif,
        lampu: rec.lampu,
        admin: rec.admin,
        tunggakanBaru,
        meterAwalBaru,
        meterAkhirBaru,
        pemakaianBaru: calc.pemakaian,
        tagihanBaru: calc.tagihan,
        totalBayarBaru: calc.totalBayar,
        terbilangBaru: calc.terbilang,
        usedFallback,
      };
    });
  }, [periodRecords, selectedAlamat, draftAkhir, carryArrears]);

  const filledDraftCount = controlRows.filter((r) => r.meterAkhirBaru !== null).length;
  const targetExists = periods.some(
    (p) => p.trim().toLowerCase() === targetPeriod.trim().toLowerCase()
  );

  const pages = useMemo(() => {
    if (controlRows.length === 0) return [];
    const chunks: (typeof controlRows)[] = [];
    for (let i = 0; i < controlRows.length; i += rowsPerPage) {
      chunks.push(controlRows.slice(i, i + rowsPerPage));
    }
    return chunks;
  }, [controlRows, rowsPerPage]);

  const totalPages = Math.max(1, pages.length);

  useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  const handlePrint = () => {
    window.print();
  };

  const handleDownloadExcel = () => {
    const rows = controlRows.map((row) => ({
      No: row.no,
      Nama: row.nama,
      Alamat: row.alamat,
      'Meter Awal': row.meterAwalBaru,
      'Meter Akhir': row.meterAkhirBaru === null ? '' : row.meterAkhirBaru,
      Pemakaian: row.meterAkhirBaru === null ? '' : row.pemakaianBaru,
      Gol: row.gol,
      Tarif: row.tarif,
      Lampu: row.lampu,
      Admin: row.admin,
      Tagihan: row.meterAkhirBaru === null ? '' : row.tagihanBaru,
      Tunggakan: row.tunggakanBaru,
      'Total Bayar': row.meterAkhirBaru === null ? row.tunggakanBaru || '' : row.totalBayarBaru,
      'Status Bayar': 'Belum',
      Terbilang: row.meterAkhirBaru === null && row.tunggakanBaru === 0 ? '' : row.terbilangBaru,
      Periode: targetPeriod.trim() || suggestNextPeriod(sourcePeriod),
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'KONTROL_METERAN');
    const safeFileName = `Kontrol_Meteran_${(targetPeriod || 'Baru').replace(/[^a-zA-Z0-9_-]/g, '_')}.xlsx`;
    XLSX.writeFile(wb, safeFileName);
  };

  const handleSavePeriod = async (keepMeterAkhirBlank: boolean) => {
    if (controlRows.length === 0) return;
    if (!targetPeriod.trim()) {
      setError('Nama periode baru wajib diisi.');
      return;
    }
    setError(null);
    setMessage(null);
    setSaving(true);
    setProgress({ done: 0, total: controlRows.length });

    try {
      const inputs: WaterMeterInput[] = controlRows.map((row) => ({
        no: row.no,
        nama: row.nama,
        alamat: row.alamat,
        meterAwal: row.meterAwalBaru,
        meterAkhir: keepMeterAkhirBlank ? null : row.meterAkhirBaru,
        gol: row.gol,
        tarif: row.tarif,
        lampu: row.lampu,
        admin: row.admin,
        tunggakan: row.tunggakanBaru,
        statusBayar: 'belum',
        periode: targetPeriod.trim(),
      }));

      const saved = await onSaveNewPeriod(inputs, (done, total) => setProgress({ done, total }));
      setMessage(
        keepMeterAkhirBlank
          ? `Berhasil menyimpan ${saved} data kontrol ke DATA2025 untuk periode "${targetPeriod.trim()}" (Meter Awal dari Meter Akhir lama, Meter Akhir dikosongkan).`
          : `Berhasil menyimpan ${saved} data periode "${targetPeriod.trim()}" ke DATA2025 termasuk hasil input cepat.`
      );
      setDraftAkhir({});
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal menyimpan periode baru.');
    } finally {
      setSaving(false);
    }
  };

  const fallbackCount = controlRows.filter((r) => r.usedFallback).length;

  return (
    <div className="space-y-6">
      <style media="print">{`
        @page {
          size: A4 portrait;
          margin: 10mm;
        }
        body {
          margin: 0 !important;
          padding: 0 !important;
        }
      `}</style>
      {/* Header & controls (hidden on print) */}
      <div className="no-print space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900">
              Preview Kontrol Meteran
            </h1>
            <p className="text-sm text-slate-600 mt-1">
              Otomatis mengisi <strong>Meter Awal</strong> dari <strong>Meter Akhir</strong> periode sumber,
              mengosongkan <strong>Meter Akhir</strong>, sementara seluruh data pelanggan tetap utuh.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleDownloadExcel}
              disabled={controlRows.length === 0}
              className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              <Download className="w-4 h-4" />
              Download .xlsx
            </button>
            <button
              type="button"
              onClick={handlePrint}
              disabled={controlRows.length === 0}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              <Printer className="w-4 h-4" />
              Cetak Lembar Kontrol
            </button>
          </div>
        </div>

        {/* Config bar */}
        <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 items-end">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Ambil Meter Akhir dari Periode
              </label>
              <select
                value={sourcePeriod}
                onChange={(e) => handleSourcePeriodChange(e.target.value)}
                disabled={periods.length === 0}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                {periods.length === 0 ? (
                  <option value="">Belum ada periode</option>
                ) : (
                  periods.map((p) => (
                    <option key={p} value={p}>
                      {p}
                    </option>
                  ))
                )}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Filter Alamat
              </label>
              <select
                value={selectedAlamat}
                onChange={(e) => {
                  setSelectedAlamat(e.target.value);
                  setCurrentPage(1);
                }}
                disabled={periodRecords.length === 0}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                <option value="ALL">Semua Alamat ({periodRecords.length})</option>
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
                Label Periode Baru (Lembar Kontrol)
              </label>
              <input
                type="text"
                value={targetPeriod}
                onChange={(e) => setTargetPeriod(e.target.value)}
                placeholder="Februari 2025"
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              />
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
            <div className="inline-flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
              <button
                type="button"
                onClick={() => setViewMode('print_sheet')}
                className={`inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                  viewMode === 'print_sheet'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <FileText className="w-3.5 h-3.5" />
                Lembar Kosong
              </button>
              <button
                type="button"
                onClick={() => setViewMode('quick_input')}
                className={`inline-flex items-center justify-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                  viewMode === 'quick_input'
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <PencilLine className="w-3.5 h-3.5" />
                Input Cepat
              </button>
            </div>

            <button
              type="button"
              disabled={saving || controlRows.length === 0}
              onClick={() => handleSavePeriod(viewMode === 'print_sheet' || filledDraftCount === 0)}
              className="inline-flex items-center justify-center gap-2 px-4 py-2 text-sm font-semibold text-sky-800 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              <CalendarPlus className="w-4 h-4 shrink-0" />
              {saving && progress
                ? `Menyimpan ${progress.done}/${progress.total}...`
                : viewMode === 'quick_input' && filledDraftCount > 0
                  ? `Simpan Periode (${filledDraftCount} terisi)`
                  : 'Simpan ke DATA2025'}
            </button>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-4 pt-2 border-t border-slate-100 text-xs text-slate-600">
            <div className="flex flex-wrap items-center gap-5">
              <label className="inline-flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={carryArrears}
                  onChange={(e) => setCarryArrears(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                />
                <span>Bawa tunggakan belum lunas dari {sourcePeriod}</span>
              </label>
              <label className="inline-flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={includeTarifCols}
                  onChange={(e) => setIncludeTarifCols(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                />
                <span>Tampilkan kolom Tarif, Lampu & Admin</span>
              </label>
              <label className="inline-flex items-center gap-2">
                <span className="text-slate-600">Baris/Halaman:</span>
                <select
                  value={rowsPerPage}
                  onChange={(e) => {
                    setRowsPerPage(Number(e.target.value));
                    setCurrentPage(1);
                  }}
                  className="px-2 py-1 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700 font-mono tabular-nums"
                >
                  {[15, 20, 25, 30, 40, 50].map((num) => (
                    <option key={num} value={num}>
                      {num} baris
                    </option>
                  ))}
                </select>
              </label>
            </div>

            <div className="flex flex-wrap items-center gap-3">
              <span>
                {controlRows.length} pelanggan siap dicatat
                {selectedAlamat !== 'ALL'
                  ? ` (Alamat: ${selectedAlamat === '__EMPTY__' ? 'Tanpa Alamat' : selectedAlamat})`
                  : ''}
              </span>
              {fallbackCount > 0 && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-amber-700">
                    {fallbackCount} data memakai Meter Awal lama (Meter Akhir sebelumnya kosong)
                  </span>
                </>
              )}
              {targetExists && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-amber-700">
                    Catatan: periode &ldquo;{targetPeriod}&rdquo; sudah ada di DATA2025
                  </span>
                </>
              )}
            </div>
          </div>
        </div>

        {error && (
          <div className="flex items-start gap-2.5 p-4 rounded-xl bg-red-50 border border-red-200 text-sm text-red-700">
            <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
            <span>{error}</span>
          </div>
        )}

        {message && (
          <div className="flex items-start gap-2.5 p-4 rounded-xl bg-emerald-50 border border-emerald-200 text-sm text-emerald-900">
            <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0 mt-0.5" />
            <span>{message}</span>
          </div>
        )}
      </div>

      {/* Printable Control Sheet */}
      {controlRows.length === 0 ? (
        <div className="no-print bg-white border border-slate-200 rounded-xl p-12 text-center">
          <p className="text-sm font-medium text-slate-900">Belum ada data pada periode ini.</p>
          <p className="text-xs text-slate-500 mt-1">
            Tambahkan data pelanggan di menu Data Meter atau impor file Excel terlebih dahulu.
          </p>
        </div>
      ) : (
        <div className="space-y-4">
          {/* Screen-only pagination bar */}
          <div className="no-print flex flex-wrap items-center justify-between gap-3 bg-white border border-slate-200 rounded-xl px-4 py-3 text-xs">
            <div className="flex items-center gap-2 text-slate-700">
              <span className="font-semibold text-slate-900 font-mono tabular-nums">
                {showAllPages
                  ? `Menampilkan semua (${totalPages} halaman)`
                  : `Halaman ${currentPage} dari ${totalPages}`}
              </span>
              <span className="text-slate-400" aria-hidden="true">·</span>
              <span className="text-slate-500 font-mono tabular-nums">
                {rowsPerPage} baris/halaman ({controlRows.length} total)
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center p-0.5 bg-slate-100 rounded-lg border border-slate-200">
                <button
                  type="button"
                  onClick={() => setShowAllPages(true)}
                  className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap ${
                    showAllPages ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Semua Halaman
                </button>
                <button
                  type="button"
                  onClick={() => setShowAllPages(false)}
                  className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap ${
                    !showAllPages ? 'bg-white text-slate-900 shadow-xs' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Per Halaman
                </button>
              </div>

              {!showAllPages && totalPages > 1 && (
                <div className="inline-flex items-center gap-1">
                  <button
                    type="button"
                    onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                    disabled={currentPage <= 1}
                    aria-label="Halaman sebelumnya"
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-40"
                  >
                    <ChevronLeft className="w-3.5 h-3.5" />
                    Sebelumnya
                  </button>
                  <button
                    type="button"
                    onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                    disabled={currentPage >= totalPages}
                    aria-label="Halaman berikutnya"
                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-40"
                  >
                    Berikutnya
                    <ChevronRight className="w-3.5 h-3.5" />
                  </button>
                </div>
              )}
            </div>
          </div>

          {/* Paginated Printable Control Sheets */}
          <div className="space-y-6 print:space-y-0">
            {pages.map((pageRows, pageIndex) => {
              const pageNumber = pageIndex + 1;
              const isLastPage = pageNumber === totalPages;
              const isHiddenOnScreen = !showAllPages && pageNumber !== currentPage;
              return (
                <section
                  key={`kontrol-page-${pageNumber}`}
                  className={`print-container bg-white border border-slate-200 rounded-xl p-6 sm:p-8 print:p-0 print:block ${
                    isHiddenOnScreen ? 'hidden' : 'block'
                  } ${!isLastPage ? 'print-page-break' : ''}`}
                >
                  {/* Compact sheet metadata (no title header) */}
                  <div className="border-b border-slate-300 pb-2 mb-3 flex flex-wrap items-center justify-between gap-x-4 gap-y-1 text-xs text-slate-700">
                    <div className="flex flex-wrap items-center gap-x-4 gap-y-1">
                      <p>
                        Alamat:{' '}
                        <strong className="text-slate-900">
                          {selectedAlamat === '__EMPTY__'
                            ? 'Tanpa Alamat'
                            : selectedAlamat !== 'ALL'
                              ? selectedAlamat
                              : alamatOptions.length === 1 && hasEmptyAlamat === 0
                                ? alamatOptions[0][0]
                                : 'Semua Alamat'}
                        </strong>
                      </p>
                      <p>
                        Periode Catat: <strong className="text-slate-900">{targetPeriod || '-'}</strong>
                      </p>
                      <p>
                        Sumber Meter Awal: <strong className="text-slate-900">{sourcePeriod}</strong>
                      </p>
                      <p>
                        Total Pelanggan:{' '}
                        <strong className="font-mono tabular-nums text-slate-900">
                          {controlRows.length}
                        </strong>
                      </p>
                    </div>
                    <p className="font-semibold text-slate-900 font-mono tabular-nums">
                      Halaman {pageNumber} dari {totalPages}
                    </p>
                  </div>

                  <div className="overflow-x-auto">
                    <table className="w-auto max-w-full mx-auto text-xs border-collapse border border-slate-400">
                      <thead>
                        <tr className="bg-slate-100 text-slate-900">
                          <th className="border border-slate-400 px-1.5 py-2 text-center font-semibold w-10">
                            No
                          </th>
                          <th className="border border-slate-400 px-2 py-2 text-left font-semibold w-40">
                            Nama Pelanggan
                          </th>
                          <th className="border border-slate-400 px-1.5 py-2 text-center font-semibold w-11">
                            Gol
                          </th>
                          <th className="border border-slate-400 px-2 py-2 text-right font-semibold w-24">
                            Meter Awal
                          </th>
                          <th className="border border-slate-400 px-2 py-2 text-right font-semibold w-28">
                            Meter Akhir
                          </th>
                          {includeTarifCols && (
                            <>
                              <th className="border border-slate-400 px-2 py-2 text-right font-semibold w-24">
                                Tarif
                              </th>
                              <th className="border border-slate-400 px-2 py-2 text-right font-semibold w-24">
                                Lampu
                              </th>
                              <th className="border border-slate-400 px-2 py-2 text-right font-semibold w-24">
                                Admin
                              </th>
                            </>
                          )}
                          {viewMode === 'quick_input' && (
                            <th className="border border-slate-400 px-2 py-2 text-right font-semibold w-28">
                              Total Bayar
                            </th>
                          )}
                          <th className="border border-slate-400 px-2 py-2 text-left font-semibold w-40">
                            Keterangan
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {pageRows.map((row) => (
                          <tr key={row.source.id} className="print-break-inside-avoid">
                            <td className="border border-slate-400 px-1.5 py-2 font-mono tabular-nums text-center w-10">
                              {row.no}
                            </td>
                            <td className="border border-slate-400 px-2 py-2 font-medium text-slate-900 w-40 max-w-40 break-words">
                              {row.nama}
                            </td>
                            <td className="border border-slate-400 px-1.5 py-2 font-mono text-center w-11">
                              {row.gol}
                            </td>
                            <td
                              className={`border border-slate-400 px-2.5 py-2 font-mono tabular-nums text-right font-semibold ${
                                row.usedFallback
                                  ? 'bg-amber-50/70 print:bg-transparent'
                                  : 'bg-slate-50/70 print:bg-transparent'
                              }`}
                              title={
                                row.usedFallback
                                  ? 'Diambil dari Meter Awal lama karena Meter Akhir kosong'
                                  : 'Otomatis dari Meter Akhir periode sebelumnya'
                              }
                            >
                              {formatAngka(row.meterAwalBaru)}
                            </td>
                            <td className="border border-slate-400 px-2 py-1.5 text-right">
                              {viewMode === 'quick_input' ? (
                                <input
                                  type="number"
                                  min="0"
                                  step="any"
                                  value={draftAkhir[row.source.id] ?? ''}
                                  onChange={(e) =>
                                    setDraftAkhir((prev) => ({
                                      ...prev,
                                      [row.source.id]: e.target.value,
                                    }))
                                  }
                                  placeholder="Kosong"
                                  className="no-print w-full px-2 py-1 text-right font-mono tabular-nums text-xs border border-slate-300 rounded focus:outline-none focus:border-sky-700"
                                />
                              ) : (
                                <span
                                  className="inline-block h-5 w-full"
                                  aria-label="Kolom kosong meter akhir"
                                />
                              )}
                              {viewMode === 'quick_input' && (
                                <span className="print-only font-mono tabular-nums">
                                  {row.meterAkhirBaru === null
                                    ? ''
                                    : formatAngka(row.meterAkhirBaru)}
                                </span>
                              )}
                            </td>
                            {includeTarifCols && (
                              <>
                                <td className="border border-slate-400 px-2 py-2 font-mono tabular-nums text-right">
                                  {formatRupiah(row.tarif)}
                                </td>
                                <td className="border border-slate-400 px-2 py-2 font-mono tabular-nums text-right">
                                  {formatRupiah(row.lampu)}
                                </td>
                                <td className="border border-slate-400 px-2 py-2 font-mono tabular-nums text-right">
                                  {formatRupiah(row.admin)}
                                </td>
                              </>
                            )}
                            {viewMode === 'quick_input' && (
                              <td className="border border-slate-400 px-2.5 py-2 font-mono tabular-nums text-right text-slate-900 font-semibold">
                                {row.meterAkhirBaru !== null
                                  ? formatRupiah(row.totalBayarBaru)
                                  : ''}
                              </td>
                            )}
                            <td className="border border-slate-400 px-2 py-1.5 w-40">
                              <span
                                className="inline-block h-5 w-full"
                                aria-label="Kolom kosong keterangan"
                              />
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  {/* Signature footer on last page */}
                  {isLastPage && (
                    <div className="mt-8 grid grid-cols-2 gap-8 text-xs text-slate-700 print-break-inside-avoid">
                      <div>
                        <p>Tanggal Pencatatan: ______________________</p>
                        <p className="mt-1 text-slate-500">
                          * Kolom Meter Awal otomatis diambil dari Meter Akhir periode {sourcePeriod}.
                        </p>
                      </div>
                      <div className="text-center sm:text-right">
                        <p>
                          {settings.kota || '................'}, ______________________
                        </p>
                      </div>
                    </div>
                  )}

                  {/* Page number footer on every page */}
                  <div className="mt-5 pt-3 border-t border-slate-200 flex items-center justify-between text-[11px] text-slate-500">
                    <span>
                      {settings.namaInstansi} · Kontrol Meteran {targetPeriod || '-'}
                    </span>
                    <span className="font-mono tabular-nums font-medium text-slate-700">
                      Halaman {pageNumber} dari {totalPages}
                    </span>
                  </div>
                </section>
              );
            })}
          </div>
        </div>
      )}
    </div>
  );
}
