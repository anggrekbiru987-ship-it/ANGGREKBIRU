import { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertCircle,
  CheckCircle2,
  FileSpreadsheet,
  Upload,
  X,
} from 'lucide-react';
import type {
  CashKind,
  CashTransactionInput,
  UtilitySettings,
  WaterMeterInput,
} from '../types';
import {
  detectReportWorkbookSheets,
  extractCashSheetRows,
  extractSheetRows,
  mapCashRowsToInputs,
  mapRowsToInputs,
} from '../utils/excelParser';
import { formatAngka, formatRupiah } from '../utils/terbilang';

export interface ReportExcelUploadModalProps {
  open: boolean;
  onClose: () => void;
  settings: UtilitySettings;
  defaultPeriode: string;
  /** 'both' allows importing meter + cash sheets; 'cash_only' focuses strictly on Kas Manual */
  scope?: 'both' | 'cash_only';
  onImportMeter?: (
    inputs: WaterMeterInput[],
    options: {
      mode: 'append' | 'replace_period';
      autoCalculate: boolean;
      onProgress: (done: number, total: number) => void;
    }
  ) => Promise<number>;
  onImportCash: (
    inputs: CashTransactionInput[],
    onProgress: (done: number, total: number) => void
  ) => Promise<number>;
  onSuccess?: (result: {
    meterCount: number;
    cashCount: number;
    meterPeriods: string[];
    cashPeriods: string[];
  }) => void;
}

export function ReportExcelUploadModal({
  open,
  onClose,
  settings,
  defaultPeriode,
  scope = 'both',
  onImportMeter,
  onImportCash,
  onSuccess,
}: ReportExcelUploadModalProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);

  const [fileName, setFileName] = useState<string>('');
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [sheetNames, setSheetNames] = useState<string[]>([]);

  // Meter sheet state
  const [includeMeter, setIncludeMeter] = useState<boolean>(false);
  const [meterSheet, setMeterSheet] = useState<string>('');
  const [meterHeaderRow, setMeterHeaderRow] = useState<number>(0);
  const [meterMode, setMeterMode] = useState<'append' | 'replace_period'>('replace_period');
  const [meterAutoCalc, setMeterAutoCalc] = useState<boolean>(true);

  // Cash sheet state
  const [includeCash, setIncludeCash] = useState<boolean>(false);
  const [cashSheet, setCashSheet] = useState<string>('');
  const [cashHeaderRow, setCashHeaderRow] = useState<number>(0);
  const [defaultCashKind, setDefaultCashKind] = useState<CashKind>('pengeluaran');
  const [fallbackPeriode, setFallbackPeriode] = useState<string>(defaultPeriode || settings.periodeAktif);

  const [dragActive, setDragActive] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);
  const [importing, setImporting] = useState<boolean>(false);
  const [progressText, setProgressText] = useState<string>('');
  const [successMsg, setSuccessMsg] = useState<string | null>(null);

  const resetState = () => {
    setFileName('');
    setWorkbook(null);
    setSheetNames([]);
    setIncludeMeter(false);
    setMeterSheet('');
    setMeterHeaderRow(0);
    setIncludeCash(false);
    setCashSheet('');
    setCashHeaderRow(0);
    setFallbackPeriode(defaultPeriode || settings.periodeAktif);
    setError(null);
    setProgressText('');
    setSuccessMsg(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  useEffect(() => {
    if (open) {
      resetState();
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !importing) onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, importing, onClose]);

  const meterPreview = useMemo(() => {
    if (!workbook || !meterSheet || scope === 'cash_only') return [];
    const { rawRows, mapping } = extractSheetRows(workbook, meterSheet, meterHeaderRow);
    return mapRowsToInputs(rawRows, mapping, fallbackPeriode, meterAutoCalc, settings);
  }, [workbook, meterSheet, meterHeaderRow, fallbackPeriode, meterAutoCalc, settings, scope]);

  const cashPreview = useMemo(() => {
    if (!workbook || !cashSheet) return [];
    const { rawRows, mapping } = extractCashSheetRows(workbook, cashSheet, cashHeaderRow);
    return mapCashRowsToInputs(rawRows, mapping, defaultCashKind, fallbackPeriode);
  }, [workbook, cashSheet, cashHeaderRow, defaultCashKind, fallbackPeriode]);

  const meterTotalTagihan = useMemo(
    () => meterPreview.reduce((sum, r) => sum + Math.round(r.tagihan ?? 0), 0),
    [meterPreview]
  );

  const cashSummary = useMemo(() => {
    let masuk = 0;
    let keluar = 0;
    for (const tx of cashPreview) {
      if (tx.jenis === 'pemasukan') masuk += Math.round(tx.jumlah);
      else keluar += Math.round(tx.jumlah);
    }
    return { masuk, keluar };
  }, [cashPreview]);

  if (!open) return null;

  const handleLoadFile = async (file: File) => {
    setError(null);
    setSuccessMsg(null);
    const validExt = /\.(xlsx|xlsm|xls|csv)$/i.test(file.name);
    if (!validExt) {
      setError('Format file belum didukung. Gunakan file Excel (.xlsx, .xlsm, .xls) atau .csv.');
      return;
    }

    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
      if (!wb.SheetNames.length) {
        setError('File Excel tidak memiliki sheet yang dapat dibaca.');
        return;
      }

      const detected = detectReportWorkbookSheets(wb);
      setFileName(file.name);
      setWorkbook(wb);
      setSheetNames(wb.SheetNames);

      if (scope === 'cash_only') {
        const picked = detected.cashSheet ?? wb.SheetNames[0];
        const extracted = extractCashSheetRows(wb, picked);
        setIncludeMeter(false);
        setMeterSheet('');
        setIncludeCash(true);
        setCashSheet(picked);
        setCashHeaderRow(extracted.headerRowIndex);
      } else {
        const foundMeter = Boolean(detected.meterSheet && onImportMeter);
        const foundCash = Boolean(detected.cashSheet);

        if (foundMeter && detected.meterSheet) {
          setIncludeMeter(true);
          setMeterSheet(detected.meterSheet);
          setMeterHeaderRow(detected.meterHeaderRow);
        } else {
          setIncludeMeter(false);
          setMeterSheet(wb.SheetNames[0]);
          setMeterHeaderRow(0);
        }

        if (foundCash && detected.cashSheet) {
          setIncludeCash(true);
          setCashSheet(detected.cashSheet);
          setCashHeaderRow(detected.cashHeaderRow);
        } else {
          setIncludeCash(!foundMeter);
          const fallbackCashSheet = wb.SheetNames.find((s) => s !== detected.meterSheet) ?? wb.SheetNames[0];
          const extracted = extractCashSheetRows(wb, fallbackCashSheet);
          setCashSheet(fallbackCashSheet);
          setCashHeaderRow(extracted.headerRowIndex);
        }
      }
    } catch (err) {
      setError(
        err instanceof Error
          ? err.message
          : 'Gagal membaca file Excel. Pastikan file tidak rusak atau terkunci password.'
      );
    }
  };

  const handleConfirmImport = async () => {
    setError(null);
    setSuccessMsg(null);

    const doMeter = scope === 'both' && Boolean(onImportMeter) && includeMeter;
    const doCash = includeCash;

    if (!doMeter && !doCash) {
      setError('Pilih minimal satu jenis data (Data Meter atau Kas Manual) untuk diunggah.');
      return;
    }

    if (doMeter && meterPreview.length === 0) {
      setError('Tidak ada baris Data Meter yang valid pada sheet yang dipilih. Periksa pilihan sheet.');
      return;
    }

    if (doCash && cashPreview.length === 0) {
      setError(
        'Tidak ada baris Kas (Pemasukan/Pengeluaran) yang valid pada sheet yang dipilih. Pastikan ada kolom Uraian dan Total/Harga.'
      );
      return;
    }

    setImporting(true);
    try {
      let meterCount = 0;
      let cashCount = 0;

      if (doMeter && onImportMeter) {
        setProgressText(`Mengunggah ${meterPreview.length} baris Data Meter...`);
        meterCount = await onImportMeter(meterPreview, {
          mode: meterMode,
          autoCalculate: meterAutoCalc,
          onProgress: (done, total) => {
            setProgressText(`Menyimpan Data Meter (${done}/${total})...`);
          },
        });
      }

      if (doCash) {
        setProgressText(`Mengunggah ${cashPreview.length} transaksi kas...`);
        cashCount = await onImportCash(cashPreview, (done, total) => {
          setProgressText(`Menyimpan transaksi kas (${done}/${total})...`);
        });
      }

      const meterPeriods = Array.from(new Set(meterPreview.map((r) => r.periode)));
      const cashPeriods = Array.from(new Set(cashPreview.map((t) => t.periode)));

      const parts: string[] = [];
      if (meterCount > 0) parts.push(`${meterCount} data meter`);
      if (cashCount > 0) parts.push(`${cashCount} transaksi kas`);
      setSuccessMsg(`Berhasil mengunggah ${parts.join(' dan ')} ke laporan.`);
      setProgressText('');

      onSuccess?.({ meterCount, cashCount, meterPeriods, cashPeriods });
      setTimeout(() => {
        onClose();
      }, 900);
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Gagal menyimpan data dari file Excel ke database.'
      );
      setProgressText('');
    } finally {
      setImporting(false);
    }
  };

  const canSubmit =
    !importing &&
    workbook !== null &&
    ((scope === 'both' && Boolean(onImportMeter) && includeMeter && meterPreview.length > 0) ||
      (includeCash && cashPreview.length > 0));

  return (
    <div
      className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Upload File Excel ke Laporan"
      onClick={(e) => {
        if (e.target === e.currentTarget && !importing) onClose();
      }}
    >
      <div className="bg-white border border-slate-300 rounded-xl shadow-xl w-full max-w-4xl max-h-[90vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="flex items-center justify-between px-5 py-4 border-b border-slate-200 shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="w-9 h-9 rounded-lg bg-sky-50 border border-sky-200 flex items-center justify-center text-sky-700">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div>
              <h2 className="text-base font-bold text-slate-900">
                {scope === 'cash_only'
                  ? 'Upload Excel Pemasukan & Pengeluaran'
                  : 'Upload File Excel ke Laporan'}
              </h2>
              <p className="text-xs text-slate-500">
                {scope === 'cash_only'
                  ? 'Mendukung file .xlsx/.xlsm/.xls/.csv (mis. sheet TRANSAKSI atau KAS_MANUAL).'
                  : 'Otomatis mendeteksi sheet Data Meter (RINCIAN/DATA2025) dan Kas Manual (KAS_MANUAL/TRANSAKSI).'}
              </p>
            </div>
          </div>
          <button
            type="button"
            disabled={importing}
            onClick={onClose}
            aria-label="Tutup dialog upload"
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md disabled:opacity-50"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 overflow-y-auto space-y-5 flex-1">
          {error && (
            <div className="flex items-start gap-2.5 p-3.5 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700">
              <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
              <span>{error}</span>
            </div>
          )}

          {successMsg && (
            <div className="flex items-start gap-2.5 p-3.5 rounded-lg bg-emerald-50 border border-emerald-200 text-xs text-emerald-900">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              <span className="font-medium">{successMsg}</span>
            </div>
          )}

          {/* File Dropzone */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragActive(true);
            }}
            onDragLeave={() => setDragActive(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragActive(false);
              const f = e.dataTransfer.files?.[0];
              if (f) void handleLoadFile(f);
            }}
            className={`border-2 border-dashed rounded-xl p-6 text-center transition-colors ${
              dragActive
                ? 'border-sky-600 bg-sky-50'
                : 'border-slate-300 bg-slate-50/70 hover:bg-slate-50'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xlsm,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) void handleLoadFile(f);
              }}
            />
            <Upload className="w-7 h-7 text-sky-700 mx-auto" />
            <p className="text-sm font-semibold text-slate-900 mt-2">
              {fileName ? fileName : 'Tarik file Excel ke sini atau klik tombol di bawah'}
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Format didukung: .xlsx, .xlsm, .xls, .csv
            </p>
            <div className="mt-3 flex items-center justify-center gap-2">
              <button
                type="button"
                disabled={importing}
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50"
              >
                <Upload className="w-3.5 h-3.5" />
                {fileName ? 'Ganti File Excel' : 'Pilih File Excel'}
              </button>
              {fileName && !importing && (
                <button
                  type="button"
                  onClick={resetState}
                  className="px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50"
                >
                  Reset
                </button>
              )}
            </div>
          </div>

          {/* Detected Sheets & Preview */}
          {workbook && (
            <div className="space-y-4">
              {/* Data Meter Section */}
              {scope === 'both' && onImportMeter && (
                <div className="border border-slate-200 rounded-xl overflow-hidden">
                  <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                    <label className="inline-flex items-center gap-2 text-sm font-bold text-slate-900 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={includeMeter}
                        onChange={(e) => setIncludeMeter(e.target.checked)}
                        className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                      />
                      <span>Data Meter Air (DATA2025)</span>
                    </label>
                    <span className="text-xs font-mono tabular-nums text-slate-600">
                      {meterPreview.length} baris valid · {formatRupiah(meterTotalTagihan)}
                    </span>
                  </div>

                  {includeMeter && (
                    <div className="p-4 space-y-3">
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
                        <div>
                          <label className="block font-medium text-slate-700 mb-1">Sheet Excel</label>
                          <select
                            value={meterSheet}
                            onChange={(e) => {
                              const next = e.target.value;
                              setMeterSheet(next);
                              setMeterHeaderRow(0);
                            }}
                            className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                          >
                            {sheetNames.map((s) => (
                              <option key={s} value={s}>
                                {s}
                              </option>
                            ))}
                          </select>
                        </div>
                        <div>
                          <label className="block font-medium text-slate-700 mb-1">Mode Impor</label>
                          <select
                            value={meterMode}
                            onChange={(e) =>
                              setMeterMode(e.target.value as 'append' | 'replace_period')
                            }
                            className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                          >
                            <option value="replace_period">Ganti data periode yang sama</option>
                            <option value="append">Tambahkan ke data yang ada</option>
                          </select>
                        </div>
                        <div>
                          <label className="block font-medium text-slate-700 mb-1">
                            Periode Default
                          </label>
                          <input
                            type="text"
                            value={fallbackPeriode}
                            onChange={(e) => setFallbackPeriode(e.target.value)}
                            placeholder="Januari 2025"
                            className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                          />
                        </div>
                      </div>

                      <label className="inline-flex items-center gap-2 text-xs text-slate-600 cursor-pointer">
                        <input
                          type="checkbox"
                          checked={meterAutoCalc}
                          onChange={(e) => setMeterAutoCalc(e.target.checked)}
                          className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                        />
                        <span>Hitung ulang pemakaian &amp; tagihan otomatis dari angka meter</span>
                      </label>

                      {meterPreview.length > 0 ? (
                        <div className="overflow-x-auto border border-slate-200 rounded-lg">
                          <table className="w-full text-[11px] border-collapse">
                            <thead>
                              <tr className="bg-slate-100 text-slate-800">
                                <th className="px-2 py-1.5 text-left font-semibold">Periode</th>
                                <th className="px-2 py-1.5 text-center font-semibold">No</th>
                                <th className="px-2 py-1.5 text-left font-semibold">Nama</th>
                                <th className="px-2 py-1.5 text-right font-semibold">Pakai</th>
                                <th className="px-2 py-1.5 text-right font-semibold">Tagihan</th>
                                <th className="px-2 py-1.5 text-center font-semibold">Status</th>
                              </tr>
                            </thead>
                            <tbody>
                              {meterPreview.slice(0, 5).map((r, i) => (
                                <tr key={`${r.no}-${i}`} className="border-t border-slate-200">
                                  <td className="px-2 py-1 whitespace-nowrap">{r.periode}</td>
                                  <td className="px-2 py-1 text-center font-mono">{r.no}</td>
                                  <td className="px-2 py-1 font-medium text-slate-900">{r.nama}</td>
                                  <td className="px-2 py-1 text-right font-mono tabular-nums">
                                    {formatAngka(r.pemakaian ?? 0)} m³
                                  </td>
                                  <td className="px-2 py-1 text-right font-mono tabular-nums">
                                    {formatRupiah(r.tagihan ?? 0)}
                                  </td>
                                  <td className="px-2 py-1 text-center">
                                    {r.statusBayar === 'lunas' ? 'Lunas' : 'Belum'}
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                          {meterPreview.length > 5 && (
                            <p className="text-[11px] text-slate-500 px-2 py-1 bg-slate-50 border-t border-slate-200">
                              + {meterPreview.length - 5} baris lainnya akan ikut diunggah.
                            </p>
                          )}
                        </div>
                      ) : (
                        <p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-md px-3 py-2">
                          Tidak ada baris meter valid pada sheet <strong>{meterSheet}</strong>. Coba
                          pilih sheet lain.
                        </p>
                      )}
                    </div>
                  )}
                </div>
              )}

              {/* Cash Manual Section */}
              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="px-4 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                  <label className="inline-flex items-center gap-2 text-sm font-bold text-slate-900 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={includeCash}
                      disabled={scope === 'cash_only'}
                      onChange={(e) => setIncludeCash(e.target.checked)}
                      className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                    />
                    <span>Rekap Kas: Pemasukan &amp; Pengeluaran</span>
                  </label>
                  <span className="text-xs font-mono tabular-nums text-slate-600">
                    {cashPreview.length} transaksi · +{formatRupiah(cashSummary.masuk)} / -
                    {formatRupiah(cashSummary.keluar)}
                  </span>
                </div>

                {includeCash && (
                  <div className="p-4 space-y-3">
                    <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
                      <div>
                        <label className="block font-medium text-slate-700 mb-1">Sheet Excel</label>
                        <select
                          value={cashSheet}
                          onChange={(e) => {
                            const next = e.target.value;
                            setCashSheet(next);
                            if (workbook) {
                              const extracted = extractCashSheetRows(workbook, next);
                              setCashHeaderRow(extracted.headerRowIndex);
                            }
                          }}
                          className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                        >
                          {sheetNames.map((s) => (
                            <option key={s} value={s}>
                              {s}
                            </option>
                          ))}
                        </select>
                      </div>
                      <div>
                        <label className="block font-medium text-slate-700 mb-1">
                          Jenis Default (bila kolom JENIS kosong)
                        </label>
                        <select
                          value={defaultCashKind}
                          onChange={(e) => setDefaultCashKind(e.target.value as CashKind)}
                          className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                        >
                          <option value="pengeluaran">Pengeluaran</option>
                          <option value="pemasukan">Pemasukan</option>
                        </select>
                      </div>
                      <div>
                        <label className="block font-medium text-slate-700 mb-1">
                          Periode Default
                        </label>
                        <input
                          type="text"
                          value={fallbackPeriode}
                          onChange={(e) => setFallbackPeriode(e.target.value)}
                          placeholder="Januari 2025"
                          className="w-full px-2.5 py-1.5 bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                        />
                      </div>
                    </div>

                    {cashPreview.length > 0 ? (
                      <div className="overflow-x-auto border border-slate-200 rounded-lg">
                        <table className="w-full text-[11px] border-collapse">
                          <thead>
                            <tr className="bg-slate-100 text-slate-800 uppercase">
                              <th className="px-2 py-1.5 text-left font-semibold">Tanggal</th>
                              <th className="px-2 py-1.5 text-left font-semibold">Uraian</th>
                              <th className="px-2 py-1.5 text-right font-semibold">Jml</th>
                              <th className="px-2 py-1.5 text-right font-semibold">Harga</th>
                              <th className="px-2 py-1.5 text-right font-semibold">Total</th>
                              <th className="px-2 py-1.5 text-left font-semibold">Jenis Biaya</th>
                            </tr>
                          </thead>
                          <tbody>
                            {cashPreview.slice(0, 5).map((tx, i) => (
                              <tr key={`${tx.tanggal}-${i}`} className="border-t border-slate-200">
                                <td className="px-2 py-1 font-mono whitespace-nowrap">
                                  {tx.tanggal}
                                </td>
                                <td className="px-2 py-1 font-medium text-slate-900">
                                  {tx.keterangan}
                                </td>
                                <td className="px-2 py-1 text-right font-mono tabular-nums">
                                  {formatAngka(tx.qty ?? 1)}
                                </td>
                                <td className="px-2 py-1 text-right font-mono tabular-nums">
                                  {formatRupiah(tx.hargaSatuan ?? tx.jumlah)}
                                </td>
                                <td
                                  className={`px-2 py-1 text-right font-mono tabular-nums font-semibold whitespace-nowrap ${
                                    tx.jenis === 'pemasukan'
                                      ? 'text-emerald-700'
                                      : 'text-rose-700'
                                  }`}
                                >
                                  {tx.jenis === 'pemasukan' ? '+' : '-'} {formatRupiah(tx.jumlah)}
                                </td>
                                <td className="px-2 py-1 whitespace-nowrap">
                                  {tx.kategori}{' '}
                                  <span className="text-slate-500">
                                    ({tx.jenis === 'pemasukan' ? 'Masuk' : 'Keluar'})
                                  </span>
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                        {cashPreview.length > 5 && (
                          <p className="text-[11px] text-slate-500 px-2 py-1 bg-slate-50 border-t border-slate-200">
                            + {cashPreview.length - 5} transaksi lainnya akan ikut diunggah.
                          </p>
                        )}
                      </div>
                    ) : (
                      <p className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-md px-3 py-2">
                        Tidak ada baris kas valid pada sheet <strong>{cashSheet}</strong>. Pastikan
                        memiliki kolom <strong>Uraian</strong> (atau Keterangan) dan{' '}
                        <strong>Total</strong> (atau Harga).
                      </p>
                    )}
                  </div>
                )}
              </div>
            </div>
          )}

          {progressText && (
            <p className="text-xs font-medium text-sky-700 bg-sky-50 border border-sky-200 rounded-lg px-3.5 py-2.5">
              {progressText}
            </p>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex items-center justify-end gap-2 shrink-0">
          <button
            type="button"
            disabled={importing}
            onClick={onClose}
            className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50"
          >
            Batal
          </button>
          <button
            type="button"
            disabled={!canSubmit}
            onClick={() => void handleConfirmImport()}
            className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50 transition-colors"
          >
            <Upload className="w-4 h-4" />
            {importing ? 'Mengunggah...' : 'Upload ke Laporan'}
          </button>
        </div>
      </div>
    </div>
  );
}
