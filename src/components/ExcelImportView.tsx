import { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  Upload,
  FileSpreadsheet,
  Download,
  CheckCircle2,
  AlertCircle,
  ArrowRight,
  RotateCcw,
  Link2,
  RefreshCw,
} from 'lucide-react';
import type { UtilitySettings, WaterMeterInput, WaterMeterRecord } from '../types';
import { formatAngka, formatRupiah } from '../utils/terbilang';
import {
  extractSheetRows,
  mapRowsToInputs,
  normalizeExcelLink,
  parseWorkbookFromBuffer,
  TARGET_FIELDS,
  withCacheBust,
  type ExcelSyncConfig,
  type FieldKey,
} from '../utils/excelParser';

interface ExcelImportViewProps {
  existingRecords: WaterMeterRecord[];
  settings: UtilitySettings;
  syncConfig: ExcelSyncConfig;
  syncingNow: boolean;
  syncError: string | null;
  onSaveSyncConfig: (cfg: ExcelSyncConfig, triggerImmediateSync: boolean) => Promise<void>;
  onRunSyncNow: () => Promise<void>;
  onImport: (
    inputs: WaterMeterInput[],
    options: {
      mode: 'append' | 'replace_period';
      autoCalculate: boolean;
      onProgress: (done: number, total: number) => void;
    }
  ) => Promise<number>;
  onGoToData: () => void;
}

export function ExcelImportView({
  existingRecords,
  settings,
  syncConfig,
  syncingNow,
  syncError,
  onSaveSyncConfig,
  onRunSyncNow,
  onImport,
  onGoToData,
}: ExcelImportViewProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [fileName, setFileName] = useState<string>('');
  const [workbook, setWorkbook] = useState<XLSX.WorkBook | null>(null);
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [selectedSheet, setSelectedSheet] = useState<string>('');
  const [headerRowIndex, setHeaderRowIndex] = useState<number>(0);
  const [headers, setHeaders] = useState<string[]>([]);
  const [rawRows, setRawRows] = useState<Record<string, unknown>[]>([]);
  const [mapping, setMapping] = useState<Record<FieldKey, string>>({} as Record<FieldKey, string>);
  const [defaultPeriode, setDefaultPeriode] = useState<string>(settings.periodeAktif);
  const [autoCalculate, setAutoCalculate] = useState<boolean>(true);
  const [importMode, setImportMode] = useState<'append' | 'replace_period'>('append');
  const [importing, setImporting] = useState(false);
  const [progress, setProgress] = useState<{ done: number; total: number } | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [successCount, setSuccessCount] = useState<number | null>(null);

  // Auto-sync link editor state
  const [syncUrlInput, setSyncUrlInput] = useState(syncConfig.url);
  const [syncEnabled, setSyncEnabled] = useState(syncConfig.enabled);
  const [syncIntervalSec, setSyncIntervalSec] = useState(syncConfig.intervalSec);
  const [syncAutoCalc, setSyncAutoCalc] = useState(syncConfig.autoCalculate);
  const [syncMode, setSyncMode] = useState<'replace_period' | 'replace_all'>(syncConfig.mode);
  const [loadingManualLink, setLoadingManualLink] = useState(false);

  useEffect(() => {
    setSyncUrlInput(syncConfig.url);
    setSyncEnabled(syncConfig.enabled);
    setSyncIntervalSec(syncConfig.intervalSec);
    setSyncAutoCalc(syncConfig.autoCalculate);
    setSyncMode(syncConfig.mode);
  }, [syncConfig]);

  const applyParsedBuffer = (buffer: ArrayBuffer, sourceName: string) => {
    const parsed = parseWorkbookFromBuffer(buffer);
    setFileName(sourceName);
    setWorkbook(parsed.workbook);
    setSheetNames(parsed.workbook.SheetNames);
    setSelectedSheet(parsed.preferredSheet);
    setHeaderRowIndex(parsed.headerRowIndex);
    setHeaders(parsed.headers);
    setRawRows(parsed.rawRows);
    setMapping(parsed.mapping);
  };

  const handleFile = async (file: File) => {
    setError(null);
    setSuccessCount(null);
    const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
    if (!['xlsx', 'xlsm', 'xls', 'csv'].includes(ext)) {
      setError('Format file belum didukung. Gunakan file .xlsm, .xlsx, .xls, atau .csv.');
      return;
    }

    try {
      const buffer = await file.arrayBuffer();
      applyParsedBuffer(buffer, file.name);
    } catch (err) {
      console.error(err);
      setError(
        err instanceof Error
          ? err.message
          : 'Gagal membaca file Excel. Pastikan file tidak terkunci kata sandi atau rusak.'
      );
    }
  };

  const handleSaveAndSyncLink = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    try {
      normalizeExcelLink(syncUrlInput);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Tautan tidak valid.');
      return;
    }

    const nextCfg: ExcelSyncConfig = {
      url: syncUrlInput.trim(),
      enabled: syncEnabled,
      intervalSec: syncIntervalSec,
      autoCalculate: syncAutoCalc,
      mode: syncMode,
      lastSyncAt: syncConfig.lastSyncAt,
      lastSignature: syncUrlInput.trim() === syncConfig.url ? syncConfig.lastSignature : null,
    };

    await onSaveSyncConfig(nextCfg, true);
  };

  const handleDisconnectLink = async () => {
    setError(null);
    await onSaveSyncConfig(
      {
        ...syncConfig,
        url: '',
        enabled: false,
        lastSyncAt: null,
        lastSignature: null,
      },
      false
    );
  };

  const handlePreviewFromLink = async () => {
    setError(null);
    setSuccessCount(null);
    let normalized: { fetchUrl: string; displayName: string };
    try {
      normalized = normalizeExcelLink(syncUrlInput);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Tautan tidak valid.');
      return;
    }

    setLoadingManualLink(true);
    try {
      const res = await fetch(withCacheBust(normalized.fetchUrl), {
        method: 'GET',
        credentials: 'omit',
        cache: 'no-store',
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const buffer = await res.arrayBuffer();
      if (buffer.byteLength === 0) throw new Error('empty');
      applyParsedBuffer(buffer, normalized.displayName);
    } catch (err) {
      console.error(err);
      setError(
        'Gagal mengunduh file dari tautan tersebut. Pastikan tautan bersifat publik (siapa saja dengan link dapat melihat) atau unggah file Excel langsung dari perangkat.'
      );
    } finally {
      setLoadingManualLink(false);
    }
  };

  const handleSheetChange = (sheet: string) => {
    setSelectedSheet(sheet);
    setSuccessCount(null);
    if (!workbook) return;
    const extracted = extractSheetRows(workbook, sheet, headerRowIndex);
    setHeaders(extracted.headers);
    setRawRows(extracted.rawRows);
    setMapping(extracted.mapping);
  };

  const handleHeaderRowChange = (val: number) => {
    const idx = Math.max(0, Math.min(20, val));
    setHeaderRowIndex(idx);
    setSuccessCount(null);
    if (!workbook || !selectedSheet) return;
    const extracted = extractSheetRows(workbook, selectedSheet, idx);
    setHeaders(extracted.headers);
    setRawRows(extracted.rawRows);
    setMapping(extracted.mapping);
  };

  const mappedRecords = useMemo<WaterMeterInput[]>(
    () => mapRowsToInputs(rawRows, mapping, defaultPeriode, autoCalculate, settings),
    [rawRows, mapping, defaultPeriode, autoCalculate, settings]
  );

  const handleDownloadTemplate = () => {
    const templateRows = [
      {
        No: '001',
        Nama: 'Ahmad Suryadi',
        Alamat: 'RT 01 / RW 01 No. 04',
        'Meter Awal': 120,
        'Meter Akhir': 138,
        Pemakaian: 18,
        Gol: 'R1',
        Tarif: 2500,
        Lampu: 5000,
        Admin: 3000,
        Tagihan: 53000,
        Tunggakan: 0,
        'Status Bayar': 'Lunas',
        Terbilang: 'Lima Puluh Tiga Ribu Rupiah',
        Periode: settings.periodeAktif || 'Januari 2025',
      },
      {
        No: '002',
        Nama: 'Siti Aminah',
        Alamat: 'RT 01 / RW 01 No. 09',
        'Meter Awal': 85,
        'Meter Akhir': 99,
        Pemakaian: 14,
        Gol: 'R1',
        Tarif: 2500,
        Lampu: 5000,
        Admin: 3000,
        Tagihan: 43000,
        Tunggakan: 38000,
        'Status Bayar': 'Belum',
        Terbilang: 'Delapan Puluh Satu Ribu Rupiah',
        Periode: settings.periodeAktif || 'Januari 2025',
      },
    ];
    const ws = XLSX.utils.json_to_sheet(templateRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'DATA2025');
    XLSX.writeFile(wb, 'Template_DATA2025.xlsx');
  };

  const handleCommitImport = async () => {
    if (mappedRecords.length === 0) {
      setError('Tidak ada baris valid untuk diimpor. Periksa pemetaan kolom.');
      return;
    }
    setError(null);
    setSuccessCount(null);
    setImporting(true);
    setProgress({ done: 0, total: mappedRecords.length });
    try {
      const count = await onImport(mappedRecords, {
        mode: importMode,
        autoCalculate,
        onProgress: (done, total) => setProgress({ done, total }),
      });
      setSuccessCount(count);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Gagal mengimpor data ke DATA2025.');
    } finally {
      setImporting(false);
    }
  };

  const handleReset = () => {
    setFileName('');
    setWorkbook(null);
    setSheetNames([]);
    setSelectedSheet('');
    setHeaders([]);
    setRawRows([]);
    setMapping({} as Record<FieldKey, string>);
    setSuccessCount(null);
    setError(null);
    setProgress(null);
    if (inputRef.current) inputRef.current.value = '';
  };

  const affectedPeriods = Array.from(new Set(mappedRecords.map((r) => r.periode)));
  const existingOverlapCount = existingRecords.filter((r) =>
    affectedPeriods.some((p) => p.toLowerCase() === r.periode.toLowerCase())
  ).length;

  const formattedLastSync = useMemo(() => {
    if (!syncConfig.lastSyncAt) return null;
    try {
      return new Intl.DateTimeFormat('id-ID', {
        dateStyle: 'medium',
        timeStyle: 'medium',
      }).format(new Date(syncConfig.lastSyncAt));
    } catch {
      return syncConfig.lastSyncAt;
    }
  }, [syncConfig.lastSyncAt]);

  return (
    <div className="space-y-6 max-w-6xl">
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Impor & Sinkronisasi Excel
          </h1>
          <p className="text-sm text-slate-600 mt-1">
            Hubungkan tautan <strong>Google Sheets</strong> / file Excel agar perubahan di spreadsheet otomatis diperbarui ke <strong>DATA2025</strong>, atau unggah file manual.
          </p>
        </div>
        <button
          type="button"
          onClick={handleDownloadTemplate}
          className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
        >
          <Download className="w-4 h-4" />
          Download Template .xlsx
        </button>
      </div>

      {(error || syncError) && (
        <div className="flex items-start gap-2.5 p-4 rounded-xl bg-red-50 border border-red-200 text-sm text-red-700">
          <AlertCircle className="w-5 h-5 shrink-0 mt-0.5" />
          <span>{error || syncError}</span>
        </div>
      )}

      {successCount !== null && (
        <div className="flex flex-wrap items-center justify-between gap-4 p-4 rounded-xl bg-emerald-50 border border-emerald-200 text-sm text-emerald-900">
          <div className="flex items-center gap-2.5">
            <CheckCircle2 className="w-5 h-5 text-emerald-700 shrink-0" />
            <span>
              Berhasil mengimpor <strong className="font-mono tabular-nums">{successCount}</strong> baris
              ke database <strong>DATA2025</strong>.
            </span>
          </div>
          <button
            type="button"
            onClick={onGoToData}
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-white bg-emerald-700 rounded-lg hover:bg-emerald-800 transition-colors whitespace-nowrap"
          >
            Lihat Database DATA2025
            <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>
      )}

      {/* Auto-Sync Link Panel */}
      <section className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4 border-b border-slate-100 pb-4">
          <div className="flex items-start gap-2.5">
            <Link2 className="w-5 h-5 text-sky-700 shrink-0 mt-0.5" />
            <div>
              <h2 className="text-base font-semibold text-slate-900">
                Sinkronisasi Otomatis Link Excel / Google Sheets
              </h2>
              <p className="text-xs text-slate-500 mt-0.5 leading-relaxed">
                Saat file di tautan diubah, aplikasi akan mendeteksi perubahan secara berkala dan memperbarui database <strong>DATA2025</strong> otomatis. Pastikan izin akses tautan adalah &ldquo;Siapa saja yang memiliki link dapat melihat&rdquo;.
              </p>
            </div>
          </div>

          {syncConfig.url && (
            <div className="flex items-center gap-2 shrink-0">
              <button
                type="button"
                disabled={syncingNow}
                onClick={() => void onRunSyncNow()}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold text-sky-800 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 disabled:opacity-50 whitespace-nowrap"
              >
                <RefreshCw className={`w-3.5 h-3.5 ${syncingNow ? 'animate-spin' : ''}`} />
                {syncingNow ? 'Menyinkronkan...' : 'Sinkronkan Sekarang'}
              </button>
              <button
                type="button"
                disabled={syncingNow}
                onClick={() => void handleDisconnectLink()}
                className="px-3 py-1.5 text-xs font-medium text-red-700 bg-white border border-red-200 rounded-lg hover:bg-red-50 whitespace-nowrap"
              >
                Putus Link
              </button>
            </div>
          )}
        </div>

        <form onSubmit={(e) => void handleSaveAndSyncLink(e)} className="space-y-4">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1.5">
              Tautan (URL) Google Sheets atau File Excel (.xlsx / .xlsm / .xls / .csv)
            </label>
            <div className="flex flex-col sm:flex-row gap-2">
              <input
                type="url"
                value={syncUrlInput}
                onChange={(e) => setSyncUrlInput(e.target.value)}
                placeholder="https://docs.google.com/spreadsheets/d/... atau https://.../DATA2025.xlsx"
                className="flex-1 px-3.5 py-2.5 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              />
              <button
                type="button"
                disabled={loadingManualLink || !syncUrlInput.trim()}
                onClick={() => void handlePreviewFromLink()}
                className="px-4 py-2.5 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
              >
                {loadingManualLink ? 'Memuat...' : 'Preview Kolom'}
              </button>
              <button
                type="submit"
                disabled={syncingNow || !syncUrlInput.trim()}
                className="inline-flex items-center justify-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-50 transition-colors whitespace-nowrap"
              >
                <RefreshCw className={`w-4 h-4 ${syncingNow ? 'animate-spin' : ''}`} />
                {syncingNow ? 'Menyinkronkan...' : 'Simpan & Sinkronkan'}
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 pt-1">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Cek Perubahan Otomatis
              </label>
              <div className="flex items-center gap-3">
                <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer whitespace-nowrap">
                  <input
                    type="checkbox"
                    checked={syncEnabled}
                    onChange={(e) => setSyncEnabled(e.target.checked)}
                    className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                  />
                  <span>Aktifkan</span>
                </label>
                <select
                  value={syncIntervalSec}
                  onChange={(e) => setSyncIntervalSec(Number(e.target.value))}
                  disabled={!syncEnabled}
                  className="flex-1 px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700 disabled:opacity-50"
                >
                  <option value={30}>Setiap 30 detik</option>
                  <option value={60}>Setiap 1 menit</option>
                  <option value={300}>Setiap 5 menit</option>
                </select>
              </div>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1.5">
                Cara Memperbarui Database
              </label>
              <select
                value={syncMode}
                onChange={(e) => setSyncMode(e.target.value as 'replace_period' | 'replace_all')}
                className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
              >
                <option value="replace_period">Ganti periode yang ada di file</option>
                <option value="replace_all">Ganti seluruh isi DATA2025</option>
              </select>
            </div>

            <div className="flex items-end pb-1">
              <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={syncAutoCalc}
                  onChange={(e) => setSyncAutoCalc(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                />
                <span>Hitung ulang Pemakaian, Tagihan & Terbilang</span>
              </label>
            </div>
          </div>

          {formattedLastSync && (
            <p className="text-xs text-slate-500 pt-2 border-t border-slate-100">
              Terakhir sinkron: <span className="font-medium text-slate-700">{formattedLastSync}</span>
              {syncConfig.enabled ? ` · Auto-sinkron aktif setiap ${syncConfig.intervalSec >= 60 ? `${syncConfig.intervalSec / 60} menit` : `${syncConfig.intervalSec} detik`}` : ' · Auto-sinkron nonaktif'}
            </p>
          )}
        </form>
      </section>

      {/* Manual Upload Link & Dropzone */}
      {!workbook ? (
        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragging(false);
            const dropped = e.dataTransfer.files?.[0];
            if (dropped) void handleFile(dropped);
          }}
          className={`border-2 border-dashed rounded-xl p-8 text-center transition-colors ${
            dragging
              ? 'border-sky-600 bg-sky-50'
              : 'border-slate-300 bg-white'
          }`}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".xlsm,.xlsx,.xls,.csv"
            className="hidden"
            onChange={(e) => {
              const f = e.target.files?.[0];
              if (f) void handleFile(f);
            }}
          />
          <p className="text-sm text-slate-700">
            Ingin unggah sekali saja?{' '}
            <a
              href="#upload-excel"
              onClick={(e) => {
                e.preventDefault();
                inputRef.current?.click();
              }}
              className="inline-flex items-center gap-1 font-semibold text-sky-700 underline underline-offset-2 hover:text-sky-800 cursor-pointer"
            >
              <Upload className="w-3.5 h-3.5" />
              Pilih file Excel dari perangkat
            </a>{' '}
            atau seret &amp; lepas file ke sini.
          </p>
          <p className="text-xs text-slate-400 mt-1.5">
            Mendukung .xlsm, .xlsx, .xls, dan .csv
          </p>
        </div>
      ) : (
        <div className="space-y-6">
          {/* File & Sheet selector bar */}
          <section className="bg-white border border-slate-200 rounded-xl p-5 space-y-5">
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 pb-4">
              <div className="flex items-center gap-3 min-w-0">
                <FileSpreadsheet className="w-6 h-6 text-sky-700 shrink-0" />
                <div className="min-w-0">
                  <p className="text-sm font-semibold text-slate-900 truncate">{fileName}</p>
                  <p className="text-xs text-slate-500">
                    {sheetNames.length} sheet · {rawRows.length} baris terbaca · {mappedRecords.length} baris valid
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={handleReset}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Tutup Preview
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">Pilih Sheet</label>
                <select
                  value={selectedSheet}
                  onChange={(e) => handleSheetChange(e.target.value)}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                >
                  {sheetNames.map((s) => (
                    <option key={s} value={s}>
                      {s}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Baris Judul Kolom (Header)
                </label>
                <input
                  type="number"
                  min={1}
                  max={20}
                  value={headerRowIndex + 1}
                  onChange={(e) => handleHeaderRowChange(Number(e.target.value) - 1)}
                  className="w-full px-3 py-2 text-sm font-mono tabular-nums bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Periode Default (jika kosong)
                </label>
                <input
                  type="text"
                  value={defaultPeriode}
                  onChange={(e) => setDefaultPeriode(e.target.value)}
                  placeholder="Januari 2025"
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">Mode Impor</label>
                <select
                  value={importMode}
                  onChange={(e) => setImportMode(e.target.value as 'append' | 'replace_period')}
                  className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                >
                  <option value="append">Tambahkan ke DATA2025</option>
                  <option value="replace_period">Ganti periode yang sama</option>
                </select>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-4 pt-1">
              <label className="inline-flex items-center gap-2 text-sm text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={autoCalculate}
                  onChange={(e) => setAutoCalculate(e.target.checked)}
                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                />
                <span>Hitung ulang otomatis Pemakaian, Tagihan, dan Terbilang</span>
              </label>

              {importMode === 'replace_period' && existingOverlapCount > 0 && (
                <p className="text-xs text-amber-700">
                  Perhatian: {existingOverlapCount} data lama pada periode {affectedPeriods.join(', ')} akan diganti.
                </p>
              )}
            </div>
          </section>

          {/* Column mapping grid */}
          <section className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
            <div className="border-b border-slate-200 pb-3">
              <h2 className="text-base font-semibold text-slate-900">Pemetaan Kolom</h2>
              <p className="text-xs text-slate-500 mt-0.5">
                Sesuaikan kolom dari Excel ke masing-masing field database DATA2025.
              </p>
            </div>
            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
              {TARGET_FIELDS.map((field) => (
                <div key={field.key}>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    {field.label}
                    {field.required && <span className="text-red-600 ml-0.5">*</span>}
                  </label>
                  <select
                    value={mapping[field.key] ?? ''}
                    onChange={(e) =>
                      setMapping((prev) => ({ ...prev, [field.key]: e.target.value }))
                    }
                    className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                  >
                    <option value="">— Tidak dipetakan —</option>
                    {headers.map((h) => (
                      <option key={h} value={h}>
                        {h}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
            </div>
          </section>

          {/* Preview table */}
          <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="flex flex-wrap items-center justify-between gap-4 px-5 py-4 border-b border-slate-200">
              <div>
                <h2 className="text-base font-semibold text-slate-900">
                  Preview Data ({Math.min(12, mappedRecords.length)} dari {mappedRecords.length} baris)
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Periksa angka dan ejaan sebelum menyimpan ke Firestore DATA2025.
                </p>
              </div>
              <button
                type="button"
                disabled={importing || mappedRecords.length === 0}
                onClick={handleCommitImport}
                className="inline-flex items-center gap-2 px-5 py-2.5 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-60 transition-colors whitespace-nowrap"
              >
                <Upload className="w-4 h-4" />
                {importing && progress
                  ? `Mengimpor ${progress.done}/${progress.total}...`
                  : `Impor ${mappedRecords.length} Baris ke DATA2025`}
              </button>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-xs">
                <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                  <tr>
                    <th className="px-3 py-2.5 text-left font-medium whitespace-nowrap">No</th>
                    <th className="px-3 py-2.5 text-left font-medium whitespace-nowrap">Nama</th>
                    <th className="px-3 py-2.5 text-left font-medium whitespace-nowrap">Alamat</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">M. Awal</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">M. Akhir</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Pakai</th>
                    <th className="px-3 py-2.5 text-left font-medium whitespace-nowrap">Gol</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Tarif</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Lampu</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Admin</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Tagihan</th>
                    <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Tunggakan</th>
                    <th className="px-3 py-2.5 text-left font-medium whitespace-nowrap">Status</th>
                    <th className="px-3 py-2.5 text-left font-medium whitespace-nowrap">Terbilang</th>
                    <th className="px-3 py-2.5 text-left font-medium whitespace-nowrap">Periode</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {mappedRecords.slice(0, 12).map((rec, i) => (
                    <tr key={i} className="hover:bg-slate-50">
                      <td className="px-3 py-2 font-mono tabular-nums whitespace-nowrap">{rec.no}</td>
                      <td className="px-3 py-2 font-medium text-slate-900 whitespace-nowrap">{rec.nama}</td>
                      <td className="px-3 py-2 text-slate-600 max-w-[160px] truncate">{rec.alamat || '-'}</td>
                      <td className="px-3 py-2 font-mono tabular-nums text-right">{formatAngka(rec.meterAwal)}</td>
                      <td className="px-3 py-2 font-mono tabular-nums text-right">
                        {rec.meterAkhir === null ? '—' : formatAngka(rec.meterAkhir)}
                      </td>
                      <td className="px-3 py-2 font-mono tabular-nums text-right">
                        {rec.meterAkhir === null ? '—' : formatAngka(rec.pemakaian)}
                      </td>
                      <td className="px-3 py-2 font-mono whitespace-nowrap">{rec.gol}</td>
                      <td className="px-3 py-2 font-mono tabular-nums text-right whitespace-nowrap">{formatRupiah(rec.tarif)}</td>
                      <td className="px-3 py-2 font-mono tabular-nums text-right whitespace-nowrap">{formatRupiah(rec.lampu)}</td>
                      <td className="px-3 py-2 font-mono tabular-nums text-right whitespace-nowrap">{formatRupiah(rec.admin)}</td>
                      <td className="px-3 py-2 font-mono tabular-nums font-semibold text-right text-slate-900 whitespace-nowrap">
                        {rec.meterAkhir === null ? '—' : formatRupiah(rec.tagihan)}
                      </td>
                      <td className="px-3 py-2 font-mono tabular-nums text-right whitespace-nowrap">
                        {(rec.tunggakan ?? 0) > 0 ? (
                          <span className="text-red-700 font-medium">{formatRupiah(rec.tunggakan)}</span>
                        ) : (
                          <span className="text-slate-400">Rp 0</span>
                        )}
                      </td>
                      <td className="px-3 py-2 whitespace-nowrap">
                        <span className={rec.statusBayar === 'lunas' ? 'text-emerald-700 font-medium' : 'text-amber-700'}>
                          {rec.statusBayar === 'lunas' ? 'Lunas' : 'Belum'}
                        </span>
                      </td>
                      <td className="px-3 py-2 text-slate-600 italic max-w-[200px] truncate">
                        {rec.terbilang || '—'}
                      </td>
                      <td className="px-3 py-2 text-slate-700 whitespace-nowrap">{rec.periode}</td>
                    </tr>
                  ))}
                  {mappedRecords.length === 0 && (
                    <tr>
                      <td colSpan={15} className="px-4 py-8 text-center text-slate-500">
                        Belum ada data yang cocok dengan pemetaan kolom. Coba sesuaikan &ldquo;Baris Judul Kolom&rdquo; atau pilih sheet lain.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </section>
        </div>
      )}
    </div>
  );
}
