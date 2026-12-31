import { memo, useEffect, useMemo, useState } from 'react';
import { Printer, Search, CheckSquare, Square } from 'lucide-react';
import type { ReceiptLayout, StatusBayar, UtilitySettings, WaterMeterRecord } from '../types';
import { formatAngka, formatRupiah, sortByNo, terbilangRupiah } from '../utils/terbilang';
import { buildPriorArrearsMap, type PriorArrearsInfo } from '../utils/arrears';

interface ReceiptPrintViewProps {
  records: WaterMeterRecord[];
  periods: string[];
  settings: UtilitySettings;
  preselectedIds: string[];
  onClearPreselection: () => void;
  onUpdateStatus: (record: WaterMeterRecord, status: StatusBayar) => Promise<void>;
  onBatchUpdateStatus: (ids: string[], status: StatusBayar) => Promise<void>;
}

const EMPTY_ARREARS: PriorArrearsInfo = {
  unpaidPriorRecords: [],
  monthCount: 0,
  amount: 0,
  isManualOnly: false,
};

const ReceiptCard = memo(function ReceiptCard({
  record,
  arrearsInfo,
  settings,
  layout,
  showSignature,
  showMonthlyArrears,
}: {
  record: WaterMeterRecord;
  arrearsInfo: PriorArrearsInfo;
  settings: UtilitySettings;
  layout: ReceiptLayout;
  showSignature: boolean;
  showMonthlyArrears: boolean;
}) {
  const isThermal = layout === 'thermal-58' || layout === 'thermal-80';
  const isCustom6x19 = layout === '6x19';
  const biayaAir = Math.round(record.pemakaian * record.tarif);

  const effectiveTunggakan = arrearsInfo.amount;
  const tunggakanLabel =
    arrearsInfo.monthCount === 0
      ? 'Tunggakan (0 bln)'
      : arrearsInfo.isManualOnly
        ? 'Tunggakan (lalu)'
        : `Tunggakan (${arrearsInfo.monthCount} bln)`;

  const totalBayar = Math.round(record.tagihan + effectiveTunggakan);
  const terbilangText = totalBayar > 0 ? terbilangRupiah(totalBayar) : 'Nol Rupiah';
  const officerName = settings.namaPetugas.trim() || '..................';

  return (
    <article
      className={`print-break-inside-avoid bg-white ring-1 ring-slate-200 print:ring-0 text-slate-900 flex flex-col ${
        isCustom6x19
          ? 'receipt-6x19 px-1.5 pt-[1cm] pb-2 text-[10.5px] leading-snug'
          : layout === 'thermal-58'
            ? 'w-[220px] px-2.5 pt-[1cm] pb-2.5 text-[10px] leading-snug font-mono'
            : layout === 'thermal-80'
              ? 'w-[300px] px-3 pt-[1cm] pb-3 text-[11px] leading-snug font-mono'
              : layout === 'a4-4'
                ? 'px-3 pt-[1cm] pb-3 text-[11px] leading-snug'
                : 'px-4 pt-[1cm] pb-4 text-xs leading-relaxed'
      }`}
    >
      {/* Top Summary Stub (outside the dotted border frame) */}
      <div className={isCustom6x19 ? 'px-1 pb-1 space-y-0.5' : 'px-1 pb-1.5 space-y-0.5'}>
        <div className="flex justify-between gap-2">
          <span className="text-slate-600 shrink-0">Periode</span>
          <span className="font-semibold text-right">{record.periode}</span>
        </div>
        <div className="flex justify-between gap-2">
          <span className="text-slate-600 shrink-0">Nama</span>
          <span className="font-semibold text-right break-words">{record.nama}</span>
        </div>
        <div className="flex justify-between gap-2">
          <span className="text-slate-600 shrink-0">Tunggakan</span>
          <span
            className={`font-mono tabular-nums text-right ${
              effectiveTunggakan > 0
                ? 'font-semibold text-red-700 print:text-red-700'
                : 'text-slate-700'
            }`}
          >
            {formatRupiah(effectiveTunggakan)}
          </span>
        </div>
        <div className="flex justify-between gap-2">
          <span className="text-slate-600 shrink-0">Tagihan</span>
          <span className="font-mono tabular-nums font-bold text-right">
            {formatRupiah(totalBayar)}
          </span>
        </div>
      </div>

      {/* Spacer between top stub and main receipt box */}
      <div className={isCustom6x19 ? 'h-[5.5em] shrink-0' : 'h-[6.5em] shrink-0'} aria-hidden="true" />

      {/* Dotted border box wrapping strictly from STRUK PEMBAYARAN header to the footer */}
      <div
        className={`flex-1 flex flex-col border-2 border-dotted border-slate-500 ${
          isCustom6x19 ? 'px-1.5 pb-2 pt-2' : 'px-2.5 pb-3 pt-2.5'
        }`}
      >
        <div className={isCustom6x19 ? 'space-y-1.5' : ''}>
          {/* Header (Detailed Receipt Section) */}
        <div
          className={`border-b border-slate-800 ${
            isCustom6x19 ? 'pb-2 mb-2' : 'pb-2 mb-2.5'
          }`}
        >
          <div className="flex items-center gap-2">
            <img
              src="/assets/aistudio/LOGO_a3373046.png"
              alt="Logo Tirta Katu"
              className={`shrink-0 object-contain ${
                isCustom6x19 ? 'w-12 h-12' : isThermal ? 'w-11 h-11' : 'w-14 h-14'
              }`}
            />
            <div className="flex-1 text-center min-w-0">
              <p
                className={`font-bold text-slate-900 uppercase leading-tight ${
                  isCustom6x19 ? 'text-[9px]' : isThermal ? 'text-[9.5px]' : 'text-[11px]'
                }`}
              >
                STRUK PEMBAYARAN IURAN PEMAKAIAN AIR PAMDUS TIRTA KATU
              </p>
              {settings.alamatKantor && (
                <p
                  className={`${
                    isCustom6x19 ? 'text-[8px] mt-0.5' : 'text-[9px] mt-0.5'
                  } text-slate-600 leading-tight`}
                >
                  {settings.alamatKantor}
                </p>
              )}
              {settings.telepon && (
                <p className={`${isCustom6x19 ? 'text-[8px]' : 'text-[9px]'} text-slate-600 leading-tight`}>
                  Telp/WA: {settings.telepon}
                </p>
              )}
            </div>
          </div>
        </div>

        {/* Customer Identity */}
        <div
          className={`border-b border-dotted border-slate-400 ${
            isCustom6x19 ? 'space-y-0.5 pb-2 mb-2' : 'space-y-0.5 pb-1.5 mb-1.5'
          }`}
        >
          <div className="flex justify-between gap-2">
            <span className="text-slate-600 shrink-0">Periode</span>
            <span className="font-semibold text-right">{record.periode}</span>
          </div>
          <div className="flex justify-between gap-2">
            <span className="text-slate-600 shrink-0">No. Pel</span>
            <span className="font-mono tabular-nums font-semibold">{record.no}</span>
          </div>
          <div className="flex justify-between gap-2">
            <span className="text-slate-600 shrink-0">Nama</span>
            <span className="font-semibold text-right break-words">{record.nama}</span>
          </div>
          {record.alamat && (
            <div className="flex justify-between gap-2">
              <span className="text-slate-600 shrink-0">Alamat</span>
              <span className={`text-right ${isCustom6x19 ? 'break-words leading-tight' : 'truncate max-w-[65%]'}`}>
                {record.alamat}
              </span>
            </div>
          )}
          {(() => {
            const golCode = record.gol || 'R1';
            const golCfg = settings.tarifGolongan.find(
              (t) => t.gol.trim().toLowerCase() === golCode.trim().toLowerCase()
            );
            return (
              <div className="space-y-0.5">
                <div className="flex justify-between gap-2">
                  <span className="text-slate-600 shrink-0">Golongan</span>
                  <span className="font-mono font-semibold text-right break-words">
                    {golCode}
                    {golCfg?.label ? ` (${golCfg.label})` : ''}
                  </span>
                </div>
                <div className="flex justify-between gap-2">
                  <span className="text-slate-600 shrink-0">Tarif/m³</span>
                  <span className="font-mono tabular-nums text-right">
                    {formatRupiah(record.tarif)}/m³
                  </span>
                </div>
              </div>
            );
          })()}
        </div>

        {/* Meter Readings */}
        <div
          className={`grid grid-cols-3 gap-1 text-center border-b border-dotted border-slate-400 bg-slate-50 print:bg-transparent ${
            isCustom6x19 ? 'py-1.5 px-1 mb-2' : 'py-1.5 px-1 pb-2 mb-2'
          }`}
        >
          <div>
            <p className={`${isCustom6x19 ? 'text-[9px]' : 'text-[9px]'} text-slate-500`}>Meter Awal</p>
            <p className="font-mono tabular-nums font-semibold">{formatAngka(record.meterAwal)}</p>
          </div>
          <div>
            <p className={`${isCustom6x19 ? 'text-[9px]' : 'text-[9px]'} text-slate-500`}>Meter Akhir</p>
            <p className="font-mono tabular-nums font-semibold">
              {record.meterAkhir === null ? '—' : formatAngka(record.meterAkhir)}
            </p>
          </div>
          <div>
            <p className={`${isCustom6x19 ? 'text-[9px]' : 'text-[9px]'} text-slate-500`}>Pemakaian</p>
            <p className="font-mono tabular-nums font-semibold">
              {record.meterAkhir === null ? '—' : `${formatAngka(record.pemakaian)} m³`}
            </p>
          </div>
        </div>

        {/* Billing Breakdown */}
        <div
          className={`border-b border-slate-800 ${
            isCustom6x19 ? 'space-y-0.5 pb-2 mb-2' : 'space-y-0.5 pb-2 mb-2'
          }`}
        >
          <div className="flex justify-between gap-1.5">
            <span className="text-slate-600">
              Air ({formatAngka(record.pemakaian)} × {formatRupiah(record.tarif)})
            </span>
            <span className="font-mono tabular-nums shrink-0">{formatRupiah(biayaAir)}</span>
          </div>
          <div className="flex justify-between gap-2">
            <span className="text-slate-600">Iuran Lampu</span>
            <span className="font-mono tabular-nums">{formatRupiah(record.lampu)}</span>
          </div>
          <div className="flex justify-between gap-2">
            <span className="text-slate-600">Biaya Admin</span>
            <span className="font-mono tabular-nums">{formatRupiah(record.admin)}</span>
          </div>
          <div
            className={`flex justify-between gap-2 border-t border-dotted border-slate-300 font-medium ${
              isCustom6x19 ? 'pt-1 mt-1' : 'pt-1 mt-1'
            }`}
          >
            <span className="text-slate-700">Tagihan Bulan Ini</span>
            <span className="font-mono tabular-nums">{formatRupiah(record.tagihan)}</span>
          </div>

          {/* Tunggakan Section */}
          <div className="flex justify-between gap-2">
            <span className={effectiveTunggakan > 0 ? 'text-slate-900 font-medium' : 'text-slate-600'}>
              {tunggakanLabel}
            </span>
            <span className={`font-mono tabular-nums ${effectiveTunggakan > 0 ? 'font-semibold text-red-700 print:text-red-700' : ''}`}>
              {formatRupiah(effectiveTunggakan)}
            </span>
          </div>

          {/* Itemized unpaid previous months */}
          {showMonthlyArrears && arrearsInfo.unpaidPriorRecords.length > 0 && (
            <div className={`pl-2.5 text-slate-600 ${isCustom6x19 ? 'pt-0.5 space-y-0.5 text-[9.5px]' : 'pt-0.5 space-y-0.5 text-[10px]'}`}>
              {arrearsInfo.unpaidPriorRecords.map((p) => (
                <div key={p.id} className="flex justify-between gap-2">
                  <span>• {p.periode}</span>
                  <span className="font-mono tabular-nums">{formatRupiah(p.tagihan)}</span>
                </div>
              ))}
            </div>
          )}
        </div>

        {/* Total */}
        <div
          className={`flex justify-between items-baseline gap-2 text-blue-700 print:text-blue-700 ${
            isCustom6x19 ? 'mb-1.5' : 'mb-2'
          }`}
        >
          <span className="font-bold uppercase tracking-wide">Total Bayar</span>
          <span
            className={`font-mono tabular-nums font-bold ${
              isCustom6x19 ? 'text-[14px]' : isThermal ? 'text-sm' : 'text-base'
            }`}
          >
            {formatRupiah(totalBayar)}
          </span>
        </div>

        {/* Terbilang */}
        <div className={`border-t border-dotted border-slate-400 ${isCustom6x19 ? 'pt-1.5 mb-1.5' : 'pt-1.5 mb-1.5'}`}>
          <p className={`${isCustom6x19 ? 'text-[9.5px] leading-snug' : 'text-[10px] leading-snug'} text-slate-600`}>
            Terbilang:{' '}
            <span className="italic font-medium text-slate-900">{terbilangText}</span>
          </p>
        </div>
      </div>

      {/* Footer group (pushed to bottom on 6x19cm slip) */}
      <div className={isCustom6x19 ? 'pt-1.5 mt-auto' : ''}>
        {/* Optional Footer Signature */}
        {showSignature && (
          <div
            className={`border-t border-dotted border-slate-400 ${
              isCustom6x19 ? 'pt-6 mt-1.5 text-[10.5px]' : 'pt-5 mt-1.5 text-[9.5px]'
            }`}
          >
            <div className="flex items-baseline justify-between gap-2">
              <p className="text-slate-600 font-medium">Petugas</p>
              <p className="font-medium underline underline-offset-2 text-right">{officerName}</p>
            </div>
          </div>
        )}

        {(() => {
          const note1 = settings.catatanStruk?.trim() || '';
          const note2 = settings.catatanStruk2?.trim() || '';
          if (!note1 && !note2) return null;
          if (note1 && note2) {
            return (
              <div
                className={`border-t border-dotted border-slate-300 text-left font-medium leading-tight space-y-0.5 ${
                  isCustom6x19 ? 'mt-1.5 pt-1 text-[8.5px]' : 'mt-1.5 pt-1 text-[9px]'
                }`}
              >
                <p className="flex items-start gap-1 text-blue-900 print:text-blue-900">
                  <span className="shrink-0">1.</span>
                  <span className="break-words">{note1}</span>
                </p>
                <p className="flex items-start gap-1 text-red-600 print:text-red-600">
                  <span className="shrink-0">2.</span>
                  <span className="break-words">{note2}</span>
                </p>
              </div>
            );
          }
          return (
            <p
              className={`border-t border-dotted border-slate-300 text-center font-medium leading-tight ${
                note1 ? 'text-blue-900 print:text-blue-900' : 'text-red-600 print:text-red-600'
              } ${isCustom6x19 ? 'mt-1.5 pt-1.5 text-[9px]' : 'mt-1.5 pt-1 text-[9px]'}`}
            >
              {note1 || note2}
            </p>
          );
        })()}
      </div>
      </div>
    </article>
  );
});

export function ReceiptPrintView({
  records,
  periods,
  settings,
  preselectedIds,
  onClearPreselection,
  onUpdateStatus,
  onBatchUpdateStatus,
}: ReceiptPrintViewProps) {
  const [selectedPeriode, setSelectedPeriode] = useState<string>(periods[0] ?? '');
  const [search, setSearch] = useState('');
  const [layout, setLayout] = useState<ReceiptLayout>('6x19');
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set(preselectedIds));
  const [showSignature, setShowSignature] = useState(true);
  const [showMonthlyArrears, setShowMonthlyArrears] = useState(true);
  const [exactSinglePage6x19, setExactSinglePage6x19] = useState(true);
  const [updatingId, setUpdatingId] = useState<string | null>(null);
  const [batchUpdating, setBatchUpdating] = useState(false);

  const handleSetSingleStatus = async (rec: WaterMeterRecord, status: StatusBayar) => {
    if (rec.statusBayar === status) return;
    setUpdatingId(rec.id);
    try {
      await onUpdateStatus(rec, status);
    } finally {
      setUpdatingId(null);
    }
  };

  const handleSetBatchStatus = async (status: StatusBayar) => {
    const ids = printableRecords.map((r) => r.id);
    if (ids.length === 0) return;
    setBatchUpdating(true);
    try {
      await onBatchUpdateStatus(ids, status);
    } finally {
      setBatchUpdating(false);
    }
  };

  useEffect(() => {
    if (preselectedIds.length > 0) {
      setSelectedIds(new Set(preselectedIds));
      const firstRec = records.find((r) => r.id === preselectedIds[0]);
      if (firstRec) setSelectedPeriode(firstRec.periode);
    }
  }, [preselectedIds, records]);

  useEffect(() => {
    if (periods.length > 0 && !selectedPeriode && preselectedIds.length === 0) {
      setSelectedPeriode(periods[0]);
    }
  }, [periods, selectedPeriode, preselectedIds.length]);

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    return records
      .filter((r) => {
        if (selectedPeriode && r.periode !== selectedPeriode) return false;
        if (!q) return true;
        return (
          r.no.toLowerCase().includes(q) ||
          r.nama.toLowerCase().includes(q) ||
          r.alamat.toLowerCase().includes(q)
        );
      })
      .sort(sortByNo);
  }, [records, selectedPeriode, search]);

  const priorArrearsMap = useMemo(
    () => buildPriorArrearsMap(records, showMonthlyArrears),
    [records, showMonthlyArrears]
  );

  const printableRecords = useMemo(() => {
    if (selectedIds.size > 0) {
      return records.filter((r) => selectedIds.has(r.id)).sort(sortByNo);
    }
    return filteredRecords;
  }, [records, filteredRecords, selectedIds]);

  const toggleId = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleAllVisible = () => {
    const allSelected = filteredRecords.every((r) => selectedIds.has(r.id));
    if (allSelected) {
      setSelectedIds(new Set());
      onClearPreselection();
    } else {
      setSelectedIds(new Set(filteredRecords.map((r) => r.id)));
    }
  };

  const handlePrint = () => {
    window.print();
  };

  return (
    <div className="space-y-6">
      {layout === '6x19' && exactSinglePage6x19 && (
        <style media="print">{`
          @page {
            size: 6cm 19cm;
            margin: 0;
          }
          body {
            margin: 0 !important;
            padding: 0 !important;
          }
        `}</style>
      )}
      {/* Toolbar hidden during print */}
      <div className="no-print space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900">
              Struk & Cetak Struk
            </h1>
            <p className="text-sm text-slate-600 mt-1">
              Pilih satu pelanggan, beberapa, atau seluruh periode untuk dicetak sekaligus.
            </p>
          </div>
          <button
            type="button"
            onClick={handlePrint}
            disabled={printableRecords.length === 0}
            className="inline-flex items-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50 transition-colors whitespace-nowrap"
          >
            <Printer className="w-4 h-4" />
            Cetak {printableRecords.length} Struk
          </button>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Periode</label>
              <select
                value={selectedPeriode}
                onChange={(e) => {
                  setSelectedPeriode(e.target.value);
                  setSelectedIds(new Set());
                  onClearPreselection();
                }}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                <option value="">Semua Periode</option>
                {periods.map((p) => (
                  <option key={p} value={p}>
                    {p}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">Cari Pelanggan</label>
              <div className="relative">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  placeholder="No, nama, atau alamat..."
                  className="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                />
              </div>
            </div>

            <div className="sm:col-span-2">
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Format Kertas Cetak
              </label>
              <div className="flex flex-wrap gap-1 p-1 bg-slate-100 rounded-lg">
                {(
                  [
                    { id: '6x19', label: '6 × 19 cm' },
                    { id: 'a4-2', label: 'A4 (2/Hal)' },
                    { id: 'a4-4', label: 'A4 (4/Hal)' },
                    { id: 'thermal-80', label: '80mm' },
                    { id: 'thermal-58', label: '58mm' },
                  ] as { id: ReceiptLayout; label: string }[]
                ).map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setLayout(opt.id)}
                    className={`flex-1 px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      layout === opt.id
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-4 pt-3 border-t border-slate-100 text-xs">
            <div className="flex flex-wrap items-center gap-5 text-slate-700">
              <label className="inline-flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={showSignature}
                  onChange={(e) => setShowSignature(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                />
                <span>Tampilkan tanda tangan petugas</span>
              </label>
              <label className="inline-flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={showMonthlyArrears}
                  onChange={(e) => setShowMonthlyArrears(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                />
                <span>Rincian tunggakan tiap bulan</span>
              </label>
              {layout === '6x19' && (
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={exactSinglePage6x19}
                    onChange={(e) => setExactSinglePage6x19(e.target.checked)}
                    className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                  />
                  <span>Kertas presisi 6 × 19 cm (1 struk/halaman)</span>
                </label>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-3">
              {printableRecords.length > 0 && (
                <div className="inline-flex items-center gap-1.5 pr-3 border-r border-slate-200">
                  <span className="text-slate-500">Ubah status ({printableRecords.length}):</span>
                  <button
                    type="button"
                    disabled={batchUpdating}
                    onClick={() => void handleSetBatchStatus('lunas')}
                    className="px-2.5 py-1 text-[11px] font-medium rounded border border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100 disabled:opacity-50 transition-colors whitespace-nowrap"
                  >
                    Lunas
                  </button>
                  <button
                    type="button"
                    disabled={batchUpdating}
                    onClick={() => void handleSetBatchStatus('belum')}
                    className="px-2.5 py-1 text-[11px] font-medium rounded border border-amber-200 bg-amber-50 text-amber-800 hover:bg-amber-100 disabled:opacity-50 transition-colors whitespace-nowrap"
                  >
                    Belum Lunas
                  </button>
                </div>
              )}
              {selectedIds.size > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    setSelectedIds(new Set());
                    onClearPreselection();
                  }}
                  className="text-sky-700 hover:underline font-medium"
                >
                  Hapus pilihan ({selectedIds.size})
                </button>
              )}
              <button
                type="button"
                onClick={toggleAllVisible}
                disabled={filteredRecords.length === 0}
                className="inline-flex items-center gap-1.5 text-slate-700 hover:text-slate-900 font-medium disabled:opacity-50"
              >
                {filteredRecords.length > 0 &&
                filteredRecords.every((r) => selectedIds.has(r.id)) ? (
                  <CheckSquare className="w-4 h-4 text-sky-700" />
                ) : (
                  <Square className="w-4 h-4 text-slate-400" />
                )}
                Pilih Semua ({filteredRecords.length})
              </button>
            </div>
          </div>
        </div>

        {/* Quick customer picker strip */}
        {filteredRecords.length > 0 && (
          <div className="bg-white border border-slate-200 rounded-xl p-4">
            <p className="text-xs font-medium text-slate-500 mb-2.5">
              Klik pelanggan untuk mencetak struk tertentu saja (jika tidak ada yang dipilih, semua pada filter akan dicetak):
            </p>
            <div className="flex flex-wrap gap-2 max-h-32 overflow-y-auto">
              {filteredRecords.map((rec) => {
                const active = selectedIds.has(rec.id);
                return (
                  <button
                    key={rec.id}
                    type="button"
                    onClick={() => toggleId(rec.id)}
                    className={`px-3 py-1.5 text-xs rounded-lg border transition-colors whitespace-nowrap ${
                      active
                        ? 'bg-sky-700 text-white border-sky-700'
                        : 'bg-slate-50 text-slate-700 border-slate-200 hover:border-sky-500'
                    }`}
                  >
                    <span className="font-mono tabular-nums mr-1.5">{rec.no}</span>
                    {rec.nama}
                  </button>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {/* Print Preview Area */}
      {printableRecords.length === 0 ? (
        <div className="no-print bg-white border border-slate-200 rounded-xl p-12 text-center">
          <p className="text-sm font-medium text-slate-900">Belum ada struk untuk ditampilkan.</p>
          <p className="text-xs text-slate-500 mt-1">
            Tambahkan atau impor data pelanggan ke DATA2025 terlebih dahulu.
          </p>
        </div>
      ) : (
        <div
          className={`print-container mx-auto ${
            layout === '6x19'
              ? exactSinglePage6x19
                ? 'flex flex-wrap gap-4 justify-center items-start print:block print:w-[6cm] print:m-0'
                : 'flex flex-wrap gap-4 justify-center items-start print:flex print:flex-wrap print:gap-2 print:justify-center print:items-start'
              : layout === 'a4-2'
                ? 'grid grid-cols-1 md:grid-cols-2 gap-4 max-w-4xl print:grid-cols-2 print:gap-4 print:max-w-full'
                : layout === 'a4-4'
                  ? 'grid grid-cols-1 sm:grid-cols-2 gap-3 max-w-4xl print:grid-cols-2 print:gap-3 print:max-w-full'
                  : 'flex flex-wrap gap-4 justify-center items-start print:flex-col print:gap-6 print:items-center'
          }`}
        >
          {printableRecords.map((rec, idx) => {
            const isLunas = rec.statusBayar === 'lunas';
            const isBusy = updatingId === rec.id || batchUpdating;
            const isLast = idx === printableRecords.length - 1;
            return (
              <div
                key={rec.id}
                className={`print-break-inside-avoid flex flex-col items-center gap-1.5 print:gap-0 ${
                  layout === 'a4-2' || layout === 'a4-4' ? 'w-full' : ''
                } ${
                  layout === '6x19' && exactSinglePage6x19 && !isLast ? 'print-page-break' : ''
                }`}
              >
                <div className={layout === 'a4-2' || layout === 'a4-4' ? 'w-full' : ''}>
                  <ReceiptCard
                    record={rec}
                    arrearsInfo={priorArrearsMap.get(rec.id) ?? EMPTY_ARREARS}
                    settings={settings}
                    layout={layout}
                    showSignature={showSignature}
                    showMonthlyArrears={showMonthlyArrears}
                  />
                </div>
                <div
                  className="no-print inline-flex items-center p-0.5 rounded-lg bg-slate-100 border border-slate-200 text-[11px]"
                  role="group"
                  aria-label={`Status pembayaran ${rec.nama}`}
                >
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={() => void handleSetSingleStatus(rec, 'belum')}
                    className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap disabled:opacity-50 ${
                      !isLunas
                        ? 'bg-amber-50 text-amber-800 border border-amber-200 shadow-xs'
                        : 'text-slate-500 hover:text-slate-800 border border-transparent'
                    }`}
                  >
                    Belum Lunas
                  </button>
                  <button
                    type="button"
                    disabled={isBusy}
                    onClick={() => void handleSetSingleStatus(rec, 'lunas')}
                    className={`px-2.5 py-1 rounded-md font-medium transition-colors whitespace-nowrap disabled:opacity-50 ${
                      isLunas
                        ? 'bg-emerald-50 text-emerald-800 border border-emerald-200 shadow-xs'
                        : 'text-slate-500 hover:text-slate-800 border border-transparent'
                    }`}
                  >
                    Lunas
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}
