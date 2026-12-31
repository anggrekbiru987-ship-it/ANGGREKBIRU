import { useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { Printer, Download, Search, CheckCircle2 } from 'lucide-react';
import type { UtilitySettings, WaterMeterRecord } from '../types';
import { computeAllCustomerArrears, type CustomerArrearsSummary } from '../utils/arrears';
import { formatAngka, formatRupiah } from '../utils/terbilang';

interface ArrearsSummaryViewProps {
  records: WaterMeterRecord[];
  settings: UtilitySettings;
  onPrintReceipt: (recordId: string) => void;
  onMarkAllPaid: (recordIds: string[], customerName: string) => Promise<void>;
}

export function ArrearsSummaryView({
  records,
  settings,
  onPrintReceipt,
  onMarkAllPaid,
}: ArrearsSummaryViewProps) {
  const [search, setSearch] = useState('');
  const [minMonths, setMinMonths] = useState<number>(1);
  const [processingKey, setProcessingKey] = useState<string | null>(null);

  const allSummaries = useMemo(() => computeAllCustomerArrears(records), [records]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return allSummaries.filter((s) => {
      if (s.unpaidCount < minMonths) return false;
      if (!q) return true;
      return (
        s.no.toLowerCase().includes(q) ||
        s.nama.toLowerCase().includes(q) ||
        s.alamat.toLowerCase().includes(q) ||
        s.items.some((it) => it.periode.toLowerCase().includes(q))
      );
    });
  }, [allSummaries, search, minMonths]);

  const kpis = useMemo(() => {
    const totalCustomers = filtered.length;
    const totalMonths = filtered.reduce((sum, s) => sum + s.unpaidCount, 0);
    const totalAmount = filtered.reduce((sum, s) => sum + s.totalArrears, 0);
    const avgAmount = totalCustomers > 0 ? Math.round(totalAmount / totalCustomers) : 0;
    return { totalCustomers, totalMonths, totalAmount, avgAmount };
  }, [filtered]);

  const handleExport = () => {
    const rows = filtered.map((s) => ({
      No: s.no,
      Nama: s.nama,
      Alamat: s.alamat,
      Gol: s.gol,
      'Jumlah Bulan': s.unpaidCount,
      'Rincian Periode': s.items
        .map((it) => `${it.periode}: ${formatRupiah(it.tagihan)}`)
        .join('; '),
      'Total Tunggakan': s.totalArrears,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'REKAP_TUNGGAKAN');
    XLSX.writeFile(wb, 'Rekap_Tunggakan_DATA2025.xlsx');
  };

  const handleSettle = async (summary: CustomerArrearsSummary) => {
    const realIds = summary.items.filter((it) => !it.isManualSaldo).map((it) => it.id);
    if (realIds.length === 0) return;
    setProcessingKey(summary.customerKey);
    try {
      await onMarkAllPaid(realIds, summary.nama);
    } finally {
      setProcessingKey(null);
    }
  };

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="no-print flex flex-wrap items-start justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Rekap Tunggakan Pelanggan
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Perhitungan otomatis berapa bulan dan total besaran tunggakan tiap pelanggan dari{' '}
            <span className="font-mono">DATA2025</span>.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleExport}
            disabled={filtered.length === 0}
            className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 transition-colors whitespace-nowrap"
          >
            <Download className="w-4 h-4" />
            Export .xlsx
          </button>
          <button
            type="button"
            onClick={() => window.print()}
            disabled={filtered.length === 0}
            className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50 transition-colors whitespace-nowrap"
          >
            <Printer className="w-4 h-4" />
            Cetak Rekap
          </button>
        </div>
      </div>

      {/* KPI Strip */}
      <section className="no-print bg-slate-200 border border-slate-200 rounded-xl overflow-hidden grid grid-cols-2 lg:grid-cols-4 gap-px">
        <div className="bg-white p-5">
          <p className="text-xs font-medium text-slate-500">Pelanggan Menunggak</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
            {formatAngka(kpis.totalCustomers)}
          </p>
          <p className="text-xs text-slate-500 mt-1">Dari data yang tampil</p>
        </div>
        <div className="bg-white p-5">
          <p className="text-xs font-medium text-slate-500">Total Bulan Tunggakan</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
            {formatAngka(kpis.totalMonths)}{' '}
            <span className="text-sm font-medium text-slate-500">bln</span>
          </p>
          <p className="text-xs text-slate-500 mt-1">Akumulasi bulan belum lunas</p>
        </div>
        <div className="bg-white p-5">
          <p className="text-xs font-medium text-slate-500">Total Besaran Tunggakan</p>
          <p className={`text-2xl font-bold font-mono tabular-nums mt-1.5 ${kpis.totalAmount > 0 ? 'text-red-700' : 'text-slate-900'}`}>
            {formatRupiah(kpis.totalAmount)}
          </p>
          <p className="text-xs text-slate-500 mt-1">Siap ditagihkan</p>
        </div>
        <div className="bg-white p-5">
          <p className="text-xs font-medium text-slate-500">Rata-rata / Pelanggan</p>
          <p className="text-2xl font-bold font-mono tabular-nums text-sky-700 mt-1.5">
            {formatRupiah(kpis.avgAmount)}
          </p>
          <p className="text-xs text-slate-500 mt-1">Per pelanggan menunggak</p>
        </div>
      </section>

      {/* Filter Bar */}
      <div className="no-print bg-white border border-slate-200 rounded-xl p-4 flex flex-wrap items-center gap-3">
        <div className="relative flex-1 min-w-[200px]">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Cari No, Nama, Alamat, atau Periode..."
            className="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
          />
        </div>

        <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
          {[
            { value: 1, label: 'Semua (≥1 bln)' },
            { value: 2, label: '≥2 Bulan' },
            { value: 3, label: '≥3 Bulan' },
          ].map((opt) => (
            <button
              key={opt.value}
              type="button"
              onClick={() => setMinMonths(opt.value)}
              className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                minMonths === opt.value
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              {opt.label}
            </button>
          ))}
        </div>
      </div>

      {/* Printable Table */}
      <div className="print-container bg-white border border-slate-200 rounded-xl overflow-hidden">
        {/* Print-only header */}
        <div className="print-only p-6 border-b-2 border-slate-900">
          <p className="text-xs uppercase tracking-wider text-slate-600">Rekap Tunggakan Air</p>
          <h2 className="text-lg font-bold text-slate-900 mt-0.5">{settings.namaInstansi}</h2>
          <p className="text-xs text-slate-600 mt-0.5">
            {kpis.totalCustomers} pelanggan · {kpis.totalMonths} bulan · Total:{' '}
            {formatRupiah(kpis.totalAmount)}
          </p>
        </div>

        {filtered.length === 0 ? (
          <div className="p-12 text-center">
            <CheckCircle2 className="w-9 h-9 text-emerald-600 mx-auto mb-3" />
            <p className="text-sm font-medium text-slate-900">
              {allSummaries.length === 0
                ? 'Semua pelanggan sudah lunas — tidak ada tunggakan.'
                : 'Tidak ada data tunggakan yang sesuai filter.'}
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="px-4 py-3 text-left font-medium whitespace-nowrap w-16">No</th>
                  <th className="px-4 py-3 text-left font-medium whitespace-nowrap">Nama</th>
                  <th className="px-4 py-3 text-left font-medium whitespace-nowrap">Alamat</th>
                  <th className="px-4 py-3 text-center font-medium whitespace-nowrap w-28">
                    Jumlah Bulan
                  </th>
                  <th className="px-4 py-3 text-left font-medium">Rincian Bulan & Besaran</th>
                  <th className="px-4 py-3 text-right font-medium whitespace-nowrap w-36">
                    Total Tunggakan
                  </th>
                  <th className="no-print px-4 py-3 text-right font-medium whitespace-nowrap w-40">
                    Aksi
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filtered.map((s) => {
                  const hasRealRows = s.items.some((it) => !it.isManualSaldo);
                  return (
                    <tr key={s.customerKey} className="hover:bg-slate-50 print-break-inside-avoid">
                      <td className="px-4 py-3 font-mono tabular-nums text-slate-700 whitespace-nowrap align-top">
                        {s.no}
                      </td>
                      <td className="px-4 py-3 font-medium text-slate-900 whitespace-nowrap align-top">
                        {s.nama}
                      </td>
                      <td className="px-4 py-3 text-slate-600 max-w-[180px] align-top">
                        {s.alamat || '-'}
                      </td>
                      <td className="px-4 py-3 font-mono tabular-nums font-semibold text-center text-slate-900 whitespace-nowrap align-top">
                        {s.unpaidCount} bulan
                      </td>
                      <td className="px-4 py-3 text-slate-700 align-top">
                        <div className="space-y-0.5">
                          {s.items.map((it) => (
                            <div key={it.id} className="flex justify-between gap-4 max-w-xs">
                              <span>{it.periode}</span>
                              <span className="font-mono tabular-nums text-slate-900">
                                {formatRupiah(it.tagihan)}
                              </span>
                            </div>
                          ))}
                        </div>
                      </td>
                      <td className="px-4 py-3 font-mono tabular-nums font-bold text-right text-red-700 print:text-slate-900 whitespace-nowrap align-top">
                        {formatRupiah(s.totalArrears)}
                      </td>
                      <td className="no-print px-4 py-3 text-right whitespace-nowrap align-top">
                        <div className="inline-flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => onPrintReceipt(s.latestRecordId)}
                            className="text-xs font-medium text-sky-700 hover:underline whitespace-nowrap"
                          >
                            Struk
                          </button>
                          {hasRealRows && (
                            <>
                              <span className="text-slate-300" aria-hidden="true">·</span>
                              <button
                                type="button"
                                disabled={processingKey === s.customerKey}
                                onClick={() => void handleSettle(s)}
                                className="text-xs font-medium text-emerald-700 hover:underline disabled:opacity-50 whitespace-nowrap"
                              >
                                {processingKey === s.customerKey ? 'Proses...' : 'Lunasi'}
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot className="bg-slate-50 border-t border-slate-200 font-semibold text-slate-900">
                <tr>
                  <td colSpan={3} className="px-4 py-3 text-right">
                    Total
                  </td>
                  <td className="px-4 py-3 text-center font-mono tabular-nums whitespace-nowrap">
                    {kpis.totalMonths} bulan
                  </td>
                  <td className="px-4 py-3 text-slate-600 font-normal">
                    {kpis.totalCustomers} pelanggan menunggak
                  </td>
                  <td className="px-4 py-3 text-right font-mono tabular-nums text-red-700 print:text-slate-900 whitespace-nowrap">
                    {formatRupiah(kpis.totalAmount)}
                  </td>
                  <td className="no-print px-4 py-3" />
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
