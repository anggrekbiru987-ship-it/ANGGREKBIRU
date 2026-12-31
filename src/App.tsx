import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, signOut, type User } from 'firebase/auth';
import * as XLSX from 'xlsx';
import {
  Droplets,
  Database,
  FileSpreadsheet,
  ClipboardCheck,
  Printer,
  Settings,
  Plus,
  Search,
  Download,
  Trash2,
  Pencil,
  LogOut,
  Menu,
  X,
  ArrowUpDown,
  Table2,
  CheckCircle2,
  CalendarClock,
  RefreshCw,
  BarChart3,
} from 'lucide-react';
import { auth } from './firebase';
import {
  batchCreateCashTransactions,
  batchCreateRecords,
  createCashTransaction,
  createRecord,
  deleteCashTransaction,
  deleteRecord,
  deleteRecordsBatch,
  fetchAllCashTransactions,
  fetchAllRecords,
  loadSettings,
  markRecordsPaidBatch,
  replacePeriodRecords,
  SAMPLE_DATA_2025,
  saveSettings,
  updateCashTransaction,
  updateRecord,
  updateStatusBayar,
  updateStatusBayarBatch,
} from './services/firestoreService';
import {
  DEFAULT_SETTINGS_BASE,
  type ActiveTab,
  type CashTransaction,
  type CashTransactionInput,
  type StatusBayar,
  type UtilitySettings,
  type WaterMeterInput,
  type WaterMeterRecord,
} from './types';
import { comparePeriodeAsc, formatAngka, formatRupiah, sortByNo } from './utils/terbilang';
import { buildPriorArrearsMap } from './utils/arrears';
import {
  computeInputsSignature,
  DEFAULT_EXCEL_SYNC_CONFIG,
  loadExcelSyncConfig,
  mapRowsToInputs,
  normalizeExcelLink,
  parseWorkbookFromBuffer,
  saveExcelSyncConfig,
  withCacheBust,
  type ExcelSyncConfig,
} from './utils/excelParser';
import { AuthGate } from './components/AuthGate';
import { RecordModal } from './components/RecordModal';
import { ExcelImportView } from './components/ExcelImportView';
import { ControlPreviewView } from './components/ControlPreviewView';
import { ArrearsSummaryView } from './components/ArrearsSummaryView';
import { ReportsView } from './components/ReportsView';
import { ReceiptPrintView } from './components/ReceiptPrintView';
import { SettingsView } from './components/SettingsView';

type SortKey = 'no' | 'nama' | 'meterAwal' | 'meterAkhir' | 'pemakaian' | 'tagihan' | 'tunggakan' | 'periode';

const NAV_ITEMS: { id: ActiveTab; label: string; icon: typeof Database }[] = [
  { id: 'data', label: 'DATA2025', icon: Database },
  { id: 'import', label: 'Impor Excel', icon: FileSpreadsheet },
  { id: 'kontrol', label: 'Kontrol Meteran', icon: ClipboardCheck },
  { id: 'tunggakan', label: 'Rekap Tunggakan', icon: CalendarClock },
  { id: 'laporan', label: 'Laporan', icon: BarChart3 },
  { id: 'struk', label: 'Struk & Cetak', icon: Printer },
  { id: 'pengaturan', label: 'Pengaturan', icon: Settings },
];

export default function App() {
  const [authReady, setAuthReady] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [activeTab, setActiveTab] = useState<ActiveTab>('data');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);

  const [records, setRecords] = useState<WaterMeterRecord[]>([]);
  const [cashTransactions, setCashTransactions] = useState<CashTransaction[]>([]);
  const [settings, setSettings] = useState<UtilitySettings>({
    ownerId: '',
    ...DEFAULT_SETTINGS_BASE,
    updatedAt: null,
  });
  const [loadingData, setLoadingData] = useState(false);
  const [dataError, setDataError] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);

  // Filters & sorting for DATA2025 table
  const [search, setSearch] = useState('');
  const [filterPeriode, setFilterPeriode] = useState<string>('');
  const [filterGol, setFilterGol] = useState<string>('');
  const [filterStatus, setFilterStatus] = useState<'all' | 'tercatat' | 'kosong' | 'belum' | 'lunas'>('all');
  const [sortKey, setSortKey] = useState<SortKey>('no');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [tablePage, setTablePage] = useState(1);
  const [tablePageSize, setTablePageSize] = useState(50);

  // Selection & modals
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());
  const [receiptPreselected, setReceiptPreselected] = useState<string[]>([]);
  const [modalOpen, setModalOpen] = useState(false);
  const [modalMode, setModalMode] = useState<'create' | 'edit'>('create');
  const [editingRecord, setEditingRecord] = useState<WaterMeterRecord | null>(null);
  const [confirmDeleteTarget, setConfirmDeleteTarget] = useState<{
    ids: string[];
    label: string;
    isDeleteAll?: boolean;
  } | null>(null);
  const [deleteAllConfirmChecked, setDeleteAllConfirmChecked] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [seeding, setSeeding] = useState(false);
  const [showGolBreakdown, setShowGolBreakdown] = useState(true);

  // Excel / Google Sheets live auto-sync
  const [syncConfig, setSyncConfig] = useState<ExcelSyncConfig>({ ...DEFAULT_EXCEL_SYNC_CONFIG });
  const [syncingNow, setSyncingNow] = useState(false);
  const [syncError, setSyncError] = useState<string | null>(null);
  const recordsRef = useRef<WaterMeterRecord[]>([]);
  const settingsRef = useRef<UtilitySettings>(settings);
  const syncRunningRef = useRef(false);

  useEffect(() => {
    recordsRef.current = records;
  }, [records]);

  useEffect(() => {
    settingsRef.current = settings;
  }, [settings]);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
    window.setTimeout(() => setToast((curr) => (curr === msg ? null : curr)), 3500);
  }, []);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, (currentUser) => {
      setUser(currentUser);
      setAuthReady(true);
    });
    return unsub;
  }, []);

  const refreshData = useCallback(async () => {
    if (!auth.currentUser) return;
    setLoadingData(true);
    setDataError(null);
    try {
      const [recs, cfg, kas] = await Promise.all([
        fetchAllRecords(),
        loadSettings(),
        fetchAllCashTransactions(),
      ]);
      setRecords(recs);
      setSettings(cfg);
      setCashTransactions(kas);
    } catch (err) {
      let readable = 'Gagal memuat database DATA2025.';
      if (err instanceof Error) {
        try {
          const parsed = JSON.parse(err.message);
          readable = parsed.error || readable;
        } catch {
          readable = err.message;
        }
      }
      setDataError(readable);
    } finally {
      setLoadingData(false);
    }
  }, []);

  useEffect(() => {
    if (authReady && user) {
      setSyncConfig(loadExcelSyncConfig(user.uid));
      void refreshData();
    } else if (authReady && !user) {
      setRecords([]);
      setCashTransactions([]);
      setSyncConfig({ ...DEFAULT_EXCEL_SYNC_CONFIG });
    }
  }, [authReady, user, refreshData]);

  const runExcelSync = useCallback(
    async (cfg: ExcelSyncConfig, options?: { force?: boolean; silentIfUnchanged?: boolean }) => {
      if (!auth.currentUser || !cfg.url.trim() || syncRunningRef.current) return;
      const uid = auth.currentUser.uid;
      syncRunningRef.current = true;
      setSyncingNow(true);
      setSyncError(null);

      try {
        const { fetchUrl } = normalizeExcelLink(cfg.url);
        const res = await fetch(withCacheBust(fetchUrl), {
          method: 'GET',
          credentials: 'omit',
          cache: 'no-store',
        });
        if (!res.ok) {
          throw new Error(`HTTP ${res.status}`);
        }
        const buffer = await res.arrayBuffer();
        if (buffer.byteLength === 0) {
          throw new Error('File dari tautan kosong.');
        }

        const parsed = parseWorkbookFromBuffer(buffer);
        const mapped = mapRowsToInputs(
          parsed.rawRows,
          parsed.mapping,
          settingsRef.current.periodeAktif,
          cfg.autoCalculate,
          settingsRef.current
        );

        if (mapped.length === 0) {
          throw new Error(
            'Tidak ada baris valid yang terbaca dari tautan Excel. Pastikan ada kolom No dan Nama.'
          );
        }

        const signature = computeInputsSignature(mapped);
        const nowIso = new Date().toISOString();

        if (!options?.force && cfg.lastSignature && signature === cfg.lastSignature) {
          if (!options?.silentIfUnchanged) {
            showToast('Data sudah terbaru — tidak ada perubahan pada file Excel.');
          }
          const updated: ExcelSyncConfig = { ...cfg, lastSyncAt: nowIso };
          setSyncConfig(updated);
          saveExcelSyncConfig(uid, updated);
          return;
        }

        const currentRecords = recordsRef.current;
        if (cfg.mode === 'replace_all') {
          if (currentRecords.length > 0) {
            await deleteRecordsBatch(currentRecords.map((r) => r.id));
          }
          await batchCreateRecords(mapped, { autoCalculate: cfg.autoCalculate });
        } else {
          const targetPeriodes = Array.from(new Set(mapped.map((m) => m.periode)));
          await replacePeriodRecords(targetPeriodes, currentRecords, mapped, {
            autoCalculate: cfg.autoCalculate,
          });
        }

        const updated: ExcelSyncConfig = {
          ...cfg,
          lastSyncAt: nowIso,
          lastSignature: signature,
        };
        setSyncConfig(updated);
        saveExcelSyncConfig(uid, updated);
        await refreshData();
        showToast(`Sinkronisasi berhasil: ${mapped.length} baris diperbarui ke DATA2025.`);
      } catch (err) {
        const msg =
          err instanceof Error && (err.message.includes('HTTP') || err.message === 'Failed to fetch')
            ? 'Gagal mengunduh perubahan dari tautan Excel. Pastikan tautan bersifat publik dan dapat diakses siapa saja dengan link.'
            : err instanceof Error
              ? err.message
              : 'Gagal menyinkronkan tautan Excel.';
        setSyncError(msg);
      } finally {
        syncRunningRef.current = false;
        setSyncingNow(false);
      }
    },
    [refreshData, showToast]
  );

  // Automatic background polling when auto-sync is enabled
  useEffect(() => {
    if (!user || !syncConfig.enabled || !syncConfig.url.trim()) return;
    const ms = Math.max(30, syncConfig.intervalSec) * 1000;
    const timer = window.setInterval(() => {
      void runExcelSync(syncConfig, { silentIfUnchanged: true });
    }, ms);
    return () => window.clearInterval(timer);
  }, [user, syncConfig, runExcelSync]);

  const handleSaveSyncConfig = async (cfg: ExcelSyncConfig, triggerImmediateSync: boolean) => {
    if (!user) return;
    setSyncConfig(cfg);
    saveExcelSyncConfig(user.uid, cfg);
    setSyncError(null);
    if (triggerImmediateSync && cfg.url.trim()) {
      await runExcelSync(cfg, { force: true });
    } else if (!cfg.url.trim()) {
      showToast('Tautan sinkronisasi Excel telah diputus.');
    }
  };

  const periods = useMemo(() => {
    const set = new Set<string>();
    records.forEach((r) => {
      if (r.periode) set.add(r.periode);
    });
    return Array.from(set).sort((a, b) => comparePeriodeAsc(b, a));
  }, [records]);

  const golOptions = useMemo(() => {
    const set = new Set<string>();
    records.forEach((r) => {
      if (r.gol) set.add(r.gol);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, 'id'));
  }, [records]);

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    const list = records.filter((r) => {
      if (filterPeriode && r.periode !== filterPeriode) return false;
      if (filterGol && r.gol !== filterGol) return false;
      if (filterStatus === 'tercatat' && r.meterAkhir === null) return false;
      if (filterStatus === 'kosong' && r.meterAkhir !== null) return false;
      if (filterStatus === 'belum' && r.statusBayar === 'lunas') return false;
      if (filterStatus === 'lunas' && r.statusBayar !== 'lunas') return false;
      if (!q) return true;
      return (
        r.no.toLowerCase().includes(q) ||
        r.nama.toLowerCase().includes(q) ||
        r.alamat.toLowerCase().includes(q) ||
        r.gol.toLowerCase().includes(q) ||
        r.periode.toLowerCase().includes(q) ||
        r.terbilang.toLowerCase().includes(q)
      );
    });

    list.sort((a, b) => {
      let cmp = 0;
      if (sortKey === 'no') cmp = sortByNo(a, b);
      else if (sortKey === 'nama') cmp = a.nama.localeCompare(b.nama, 'id');
      else if (sortKey === 'periode') cmp = comparePeriodeAsc(a.periode, b.periode);
      else if (sortKey === 'meterAwal') cmp = a.meterAwal - b.meterAwal;
      else if (sortKey === 'meterAkhir') cmp = (a.meterAkhir ?? -1) - (b.meterAkhir ?? -1);
      else if (sortKey === 'pemakaian') cmp = a.pemakaian - b.pemakaian;
      else if (sortKey === 'tagihan') cmp = a.tagihan - b.tagihan;
      else if (sortKey === 'tunggakan') cmp = (a.tunggakan ?? 0) - (b.tunggakan ?? 0);
      return sortDir === 'asc' ? cmp : -cmp;
    });

    return list;
  }, [records, search, filterPeriode, filterGol, filterStatus, sortKey, sortDir]);

  const kpis = useMemo(() => {
    const totalPelanggan = filteredRecords.length;
    const tercatat = filteredRecords.filter((r) => r.meterAkhir !== null).length;
    const belum = totalPelanggan - tercatat;
    const totalPakai = filteredRecords.reduce((acc, r) => acc + r.pemakaian, 0);
    const totalTagihan = filteredRecords.reduce((acc, r) => acc + r.tagihan, 0);
    const totalTunggakan = filteredRecords.reduce((acc, r) => acc + (r.tunggakan ?? 0), 0);
    const belumLunasCount = filteredRecords.filter((r) => r.statusBayar !== 'lunas').length;
    return { totalPelanggan, tercatat, belum, totalPakai, totalTagihan, totalTunggakan, belumLunasCount };
  }, [filteredRecords]);

  const priorArrearsMap = useMemo(() => buildPriorArrearsMap(records, true), [records]);

  const golBreakdown = useMemo(() => {
    const map = new Map<
      string,
      {
        gol: string;
        label: string;
        count: number;
        pemakaian: number;
        biayaAir: number;
        lampu: number;
        admin: number;
        tagihan: number;
        tunggakan: number;
        totalBayar: number;
        tarifSet: Set<number>;
      }
    >();

    for (const r of filteredRecords) {
      const golKey = (r.gol || 'R1').trim().toUpperCase();
      const tarifCfg = settings.tarifGolongan.find(
        (t) => t.gol.trim().toUpperCase() === golKey
      );
      const priorAmount = priorArrearsMap.get(r.id)?.amount ?? 0;
      const existing = map.get(golKey) ?? {
        gol: golKey,
        label: tarifCfg?.label || '',
        count: 0,
        pemakaian: 0,
        biayaAir: 0,
        lampu: 0,
        admin: 0,
        tagihan: 0,
        tunggakan: 0,
        totalBayar: 0,
        tarifSet: new Set<number>(),
      };

      existing.count += 1;
      existing.pemakaian += r.pemakaian;
      existing.biayaAir += Math.round(r.pemakaian * r.tarif);
      existing.lampu += r.lampu;
      existing.admin += r.admin;
      existing.tagihan += r.tagihan;
      existing.tunggakan += priorAmount;
      existing.totalBayar += r.tagihan + priorAmount;
      existing.tarifSet.add(r.tarif);

      map.set(golKey, existing);
    }

    return Array.from(map.values()).sort((a, b) => a.gol.localeCompare(b.gol, 'id'));
  }, [filteredRecords, priorArrearsMap, settings.tarifGolongan]);

  useEffect(() => {
    setTablePage(1);
  }, [search, filterPeriode, filterGol, filterStatus, sortKey, sortDir, tablePageSize]);

  const totalTablePages = useMemo(() => {
    if (tablePageSize <= 0) return 1;
    return Math.max(1, Math.ceil(filteredRecords.length / tablePageSize));
  }, [filteredRecords.length, tablePageSize]);

  const safeTablePage = Math.min(tablePage, totalTablePages);

  const visibleTableRecords = useMemo(() => {
    if (tablePageSize <= 0) return filteredRecords;
    const start = (safeTablePage - 1) * tablePageSize;
    return filteredRecords.slice(start, start + tablePageSize);
  }, [filteredRecords, safeTablePage, tablePageSize]);

  const suggestedNo = useMemo(() => {
    const targetPeriod = filterPeriode || periods[0] || settings.periodeAktif;
    const inPeriod = records.filter((r) => r.periode === targetPeriod);
    if (inPeriod.length === 0) return '001';
    const maxNum = inPeriod.reduce((max, r) => {
      const n = parseInt(r.no.replace(/\D/g, ''), 10);
      return Number.isFinite(n) && n > max ? n : max;
    }, 0);
    return String(maxNum + 1).padStart(3, '0');
  }, [records, filterPeriode, periods, settings.periodeAktif]);

  const handleSort = (key: SortKey) => {
    if (sortKey === key) {
      setSortDir((prev) => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortKey(key);
      setSortDir('asc');
    }
  };

  const toggleSelect = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAll = () => {
    const allSelected =
      filteredRecords.length > 0 && filteredRecords.every((r) => selectedIds.has(r.id));
    if (allSelected) {
      setSelectedIds(new Set());
    } else {
      setSelectedIds(new Set(filteredRecords.map((r) => r.id)));
    }
  };

  const handleSaveRecord = async (input: WaterMeterInput, recordId?: string) => {
    if (recordId) {
      await updateRecord(recordId, input, true);
      showToast(`Data pelanggan "${input.nama}" berhasil diperbarui.`);
    } else {
      await createRecord(input, true);
      showToast(`Data pelanggan "${input.nama}" ditambahkan ke DATA2025.`);
    }
    await refreshData();
  };

  const handleConfirmDelete = async () => {
    if (!confirmDeleteTarget) return;
    if (confirmDeleteTarget.isDeleteAll && !deleteAllConfirmChecked) return;
    setDeleting(true);
    try {
      const targetIds = confirmDeleteTarget.ids;
      if (targetIds.length === 1) {
        await deleteRecord(targetIds[0]);
      } else {
        await deleteRecordsBatch(targetIds);
      }
      setSelectedIds((prev) => {
        const next = new Set(prev);
        targetIds.forEach((id) => next.delete(id));
        return next;
      });
      if (confirmDeleteTarget.isDeleteAll && user) {
        const resetSync: ExcelSyncConfig = {
          ...syncConfig,
          lastSignature: null,
        };
        setSyncConfig(resetSync);
        saveExcelSyncConfig(user.uid, resetSync);
      }
      showToast(
        confirmDeleteTarget.isDeleteAll
          ? `Semua data (${targetIds.length} baris) berhasil dihapus dari DATA2025.`
          : `${targetIds.length} data berhasil dihapus dari DATA2025.`
      );
      setConfirmDeleteTarget(null);
      setDeleteAllConfirmChecked(false);
      await refreshData();
    } catch (err) {
      setDataError(err instanceof Error ? err.message : 'Gagal menghapus data.');
    } finally {
      setDeleting(false);
    }
  };

  const handleSeedSample = async () => {
    setSeeding(true);
    setDataError(null);
    try {
      await batchCreateRecords(SAMPLE_DATA_2025, { autoCalculate: true });
      showToast('8 contoh data pelanggan berhasil dimuat ke DATA2025.');
      await refreshData();
    } catch (err) {
      setDataError(err instanceof Error ? err.message : 'Gagal memuat contoh data.');
    } finally {
      setSeeding(false);
    }
  };

  const handleToggleStatusBayar = async (rec: WaterMeterRecord) => {
    const next: StatusBayar = rec.statusBayar === 'lunas' ? 'belum' : 'lunas';
    try {
      await updateStatusBayar(rec.id, next);
      setRecords((prev) =>
        prev.map((item) => (item.id === rec.id ? { ...item, statusBayar: next } : item))
      );
      showToast(
        `${rec.nama} (${rec.periode}) ditandai ${next === 'lunas' ? 'Lunas' : 'Belum Lunas'}.`
      );
    } catch (err) {
      setDataError(err instanceof Error ? err.message : 'Gagal memperbarui status pembayaran.');
    }
  };

  const handleExportExcel = () => {
    const rows = filteredRecords.map((r) => ({
      No: r.no,
      Nama: r.nama,
      Alamat: r.alamat,
      'Meter Awal': r.meterAwal,
      'Meter Akhir': r.meterAkhir === null ? '' : r.meterAkhir,
      Pemakaian: r.meterAkhir === null ? '' : r.pemakaian,
      Gol: r.gol,
      Tarif: r.tarif,
      Lampu: r.lampu,
      Admin: r.admin,
      Tagihan: r.meterAkhir === null ? '' : r.tagihan,
      Tunggakan: r.tunggakan ?? 0,
      'Total Bayar': r.meterAkhir === null && (r.tunggakan ?? 0) === 0 ? '' : r.tagihan + (r.tunggakan ?? 0),
      'Status Bayar': r.statusBayar === 'lunas' ? 'Lunas' : 'Belum',
      Terbilang: r.terbilang,
      Periode: r.periode,
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'DATA2025');
    const suffix = filterPeriode ? `_${filterPeriode.replace(/[^a-zA-Z0-9_-]/g, '_')}` : '';
    XLSX.writeFile(wb, `DATA2025${suffix}.xlsx`);
  };

  const handleOpenReceiptFor = (ids: string[]) => {
    setReceiptPreselected(ids);
    setActiveTab('struk');
  };

  const handleImportExcel = async (
    inputs: WaterMeterInput[],
    options: {
      mode: 'append' | 'replace_period';
      autoCalculate: boolean;
      onProgress: (done: number, total: number) => void;
    }
  ) => {
    let count = 0;
    if (options.mode === 'replace_period') {
      const targetPeriodes = Array.from(new Set(inputs.map((i) => i.periode)));
      count = await replacePeriodRecords(targetPeriodes, records, inputs, {
        autoCalculate: options.autoCalculate,
        onProgress: options.onProgress,
      });
    } else {
      count = await batchCreateRecords(inputs, {
        autoCalculate: options.autoCalculate,
        onProgress: options.onProgress,
      });
    }
    await refreshData();
    return count;
  };

  const handleSaveControlPeriod = async (
    inputs: WaterMeterInput[],
    onProgress: (done: number, total: number) => void
  ) => {
    const count = await batchCreateRecords(inputs, { autoCalculate: true, onProgress });
    await refreshData();
    return count;
  };

  const handleSaveSettings = async (next: Omit<UtilitySettings, 'ownerId' | 'updatedAt'>) => {
    await saveSettings(next);
    await refreshData();
  };

  const handleSignOut = async () => {
    await signOut(auth);
  };

  if (!authReady) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center">
        <p className="text-sm text-slate-600">Memuat aplikasi TirtaMeter...</p>
      </div>
    );
  }

  if (!user) {
    return <AuthGate />;
  }

  const allVisibleSelected =
    filteredRecords.length > 0 && filteredRecords.every((r) => selectedIds.has(r.id));

  return (
    <div className="min-h-screen flex bg-slate-50 text-slate-900">
      {/* Desktop Sidebar */}
      <aside className="no-print hidden lg:flex lg:flex-col lg:w-60 lg:shrink-0 bg-white border-r border-slate-200 sticky top-0 h-screen">
        <div className="h-16 px-5 flex items-center gap-2.5 border-b border-slate-200 shrink-0">
          <Droplets className="w-5 h-5 text-sky-700 shrink-0" />
          <span className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap">
            TirtaMeter
          </span>
        </div>

        <nav className="flex-1 p-3 space-y-1 overflow-y-auto" aria-label="Menu utama">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const active = activeTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => setActiveTab(item.id)}
                className={`w-full flex items-center gap-3 px-3.5 py-2.5 text-sm font-medium rounded-lg transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-sky-50 text-sky-800'
                    : 'text-slate-600 hover:bg-slate-50 hover:text-slate-900'
                }`}
              >
                <Icon className={`w-4 h-4 shrink-0 ${active ? 'text-sky-700' : 'text-slate-400'}`} />
                <span>{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="p-4 border-t border-slate-200 space-y-3 shrink-0">
          <div className="min-w-0">
            <p className="text-xs font-medium text-slate-900 truncate">
              {user.displayName || 'Petugas Air'}
            </p>
            <p className="text-xs text-slate-500 truncate">{user.email}</p>
          </div>
          <button
            type="button"
            onClick={handleSignOut}
            className="w-full inline-flex items-center justify-center gap-2 px-3 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
          >
            <LogOut className="w-3.5 h-3.5" />
            Keluar
          </button>
        </div>
      </aside>

      {/* Mobile drawer */}
      {mobileMenuOpen && (
        <div className="no-print fixed inset-0 z-50 lg:hidden flex">
          <div
            className="fixed inset-0 bg-slate-900/40"
            onClick={() => setMobileMenuOpen(false)}
          />
          <aside className="relative w-64 max-w-[80vw] bg-white border-r border-slate-200 flex flex-col h-full">
            <div className="h-14 px-4 flex items-center justify-between border-b border-slate-200">
              <div className="flex items-center gap-2">
                <Droplets className="w-5 h-5 text-sky-700" />
                <span className="text-base font-bold text-slate-900">TirtaMeter</span>
              </div>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                aria-label="Tutup menu"
                className="p-1.5 text-slate-500 hover:text-slate-900 rounded-lg"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <nav className="flex-1 p-3 space-y-1">
              {NAV_ITEMS.map((item) => {
                const Icon = item.icon;
                const active = activeTab === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => {
                      setActiveTab(item.id);
                      setMobileMenuOpen(false);
                    }}
                    className={`w-full flex items-center gap-3 px-3.5 py-2.5 text-sm font-medium rounded-lg transition-colors whitespace-nowrap ${
                      active
                        ? 'bg-sky-50 text-sky-800'
                        : 'text-slate-600 hover:bg-slate-50 hover:text-slate-900'
                    }`}
                  >
                    <Icon className={`w-4 h-4 shrink-0 ${active ? 'text-sky-700' : 'text-slate-400'}`} />
                    <span>{item.label}</span>
                  </button>
                );
              })}
            </nav>
            <div className="p-4 border-t border-slate-200">
              <p className="text-xs font-medium text-slate-900 truncate mb-0.5">
                {user.displayName || 'Petugas Air'}
              </p>
              <p className="text-xs text-slate-500 truncate mb-3">{user.email}</p>
              <button
                type="button"
                onClick={handleSignOut}
                className="w-full inline-flex items-center justify-center gap-2 px-3 py-2 text-xs font-medium text-slate-700 border border-slate-300 rounded-lg hover:bg-slate-50"
              >
                <LogOut className="w-3.5 h-3.5" />
                Keluar
              </button>
            </div>
          </aside>
        </div>
      )}

      {/* Main content area */}
      <div className="flex-1 flex flex-col min-w-0">
        {/* Top bar (mobile hamburger + desktop contextual header) */}
        <header className="no-print h-16 px-4 sm:px-6 lg:px-8 bg-white border-b border-slate-200 flex items-center justify-between gap-4 sticky top-0 z-30">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Buka menu navigasi"
              className="lg:hidden p-2 -ml-2 text-slate-600 hover:text-slate-900 rounded-lg"
            >
              <Menu className="w-5 h-5" />
            </button>
            <span className="text-sm font-medium text-slate-600 truncate">
              {settings.namaInstansi}
              <span className="mx-2 text-slate-300" aria-hidden="true">/</span>
              <span className="text-slate-900 font-semibold">
                {NAV_ITEMS.find((n) => n.id === activeTab)?.label}
              </span>
            </span>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => {
                setModalMode('create');
                setEditingRecord(null);
                setModalOpen(true);
              }}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 transition-colors whitespace-nowrap"
            >
              <Plus className="w-4 h-4" />
              Tambah Data
            </button>
          </div>
        </header>

        {/* Viewport */}
        <main className="flex-1 p-4 sm:p-6 lg:p-8 max-w-[1440px] w-full mx-auto">
          {toast && (
            <div className="no-print mb-5 flex items-center gap-2 px-4 py-3 rounded-lg bg-emerald-50 border border-emerald-200 text-sm text-emerald-900">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>{toast}</span>
            </div>
          )}

          {dataError && (
            <div className="no-print mb-5 p-4 rounded-lg bg-red-50 border border-red-200 text-sm text-red-700">
              {dataError}
            </div>
          )}

          {activeTab === 'data' && (
            <div className="space-y-6">
              {/* Heading */}
              <div className="flex flex-wrap items-start justify-between gap-4">
                <div>
                  <h1 className="text-2xl font-bold tracking-tight text-slate-900">
                    Database DATA2025
                  </h1>
                  <p className="text-sm text-slate-600 mt-1">
                    {records.length} total catatan tersimpan · {periods.length} periode aktif
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  {syncConfig.url && (
                    <button
                      type="button"
                      disabled={syncingNow}
                      onClick={() => void runExcelSync(syncConfig, { force: true })}
                      className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-sky-800 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 disabled:opacity-50 transition-colors whitespace-nowrap"
                    >
                      <RefreshCw className={`w-4 h-4 ${syncingNow ? 'animate-spin' : ''}`} />
                      {syncingNow ? 'Menyinkronkan...' : 'Sinkronkan'}
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => setActiveTab('import')}
                    className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap"
                  >
                    <FileSpreadsheet className="w-4 h-4" />
                    Impor Excel
                  </button>
                  <button
                    type="button"
                    onClick={handleExportExcel}
                    disabled={filteredRecords.length === 0}
                    className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 disabled:opacity-50 transition-colors whitespace-nowrap"
                  >
                    <Download className="w-4 h-4" />
                    Export .xlsx
                  </button>
                  <button
                    type="button"
                    disabled={records.length === 0}
                    onClick={() => {
                      setDeleteAllConfirmChecked(false);
                      setConfirmDeleteTarget({
                        ids: records.map((r) => r.id),
                        label: `SEMUA ${records.length} data pelanggan`,
                        isDeleteAll: true,
                      });
                    }}
                    className="inline-flex items-center gap-2 px-3.5 py-2 text-sm font-medium text-red-700 bg-white border border-red-200 rounded-lg hover:bg-red-50 disabled:opacity-50 transition-colors whitespace-nowrap"
                  >
                    <Trash2 className="w-4 h-4" />
                    Hapus Semua
                  </button>
                </div>
              </div>

              {/* Clean 4-column unboxed KPI strip */}
              <section className="bg-slate-200 border border-slate-200 rounded-xl overflow-hidden grid grid-cols-2 lg:grid-cols-4 gap-px">
                <div className="bg-white p-5">
                  <p className="text-xs font-medium text-slate-500">Pelanggan (Filter)</p>
                  <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
                    {formatAngka(kpis.totalPelanggan)}
                  </p>
                  <p className="text-xs text-slate-500 mt-1">
                    {kpis.tercatat} tercatat · {kpis.belum} kosong
                  </p>
                </div>
                <div className="bg-white p-5">
                  <p className="text-xs font-medium text-slate-500">Total Pemakaian</p>
                  <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
                    {formatAngka(kpis.totalPakai)} <span className="text-sm font-medium text-slate-500">m³</span>
                  </p>
                  <p className="text-xs text-slate-500 mt-1">
                    {filterPeriode || 'Semua periode'}
                  </p>
                </div>
                <div className="bg-white p-5">
                  <p className="text-xs font-medium text-slate-500">Tagihan Bulan Ini</p>
                  <p className="text-2xl font-bold font-mono tabular-nums text-sky-700 mt-1.5">
                    {formatRupiah(kpis.totalTagihan)}
                  </p>
                  <p className="text-xs text-slate-500 mt-1">
                    {kpis.belumLunasCount} belum lunas
                  </p>
                </div>
                <div className="bg-white p-5">
                  <p className="text-xs font-medium text-slate-500">Total Tunggakan</p>
                  <p className={`text-2xl font-bold font-mono tabular-nums mt-1.5 ${kpis.totalTunggakan > 0 ? 'text-red-700' : 'text-slate-900'}`}>
                    {formatRupiah(kpis.totalTunggakan)}
                  </p>
                  <p className="text-xs text-slate-500 mt-1">
                    Total bayar: {formatRupiah(kpis.totalTagihan + kpis.totalTunggakan)}
                  </p>
                </div>
              </section>

              {/* Rincian Tagihan per Golongan */}
              {golBreakdown.length > 0 && (
                <section className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                  <div className="px-5 py-3.5 flex items-center justify-between gap-3 border-b border-slate-100">
                    <div>
                      <h2 className="text-sm font-semibold text-slate-900">
                        Rincian Tagihan per Golongan
                      </h2>
                      <p className="text-xs text-slate-500 mt-0.5">
                        Ringkasan pemakaian, biaya air, lampu, admin, tagihan, dan tunggakan per golongan tarif
                      </p>
                    </div>
                    <button
                      type="button"
                      onClick={() => setShowGolBreakdown((prev) => !prev)}
                      className="text-xs font-medium text-sky-700 hover:underline whitespace-nowrap"
                    >
                      {showGolBreakdown ? 'Sembunyikan' : 'Tampilkan'}
                    </button>
                  </div>

                  {showGolBreakdown && (
                    <div className="overflow-x-auto">
                      <table className="w-full text-xs">
                        <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                          <tr>
                            <th className="px-4 py-2.5 text-left font-medium whitespace-nowrap">Golongan</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Tarif/m³</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Pelanggan</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Pemakaian</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Biaya Air</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Lampu</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Admin</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Tagihan</th>
                            <th className="px-3 py-2.5 text-right font-medium whitespace-nowrap">Tunggakan</th>
                            <th className="px-4 py-2.5 text-right font-medium whitespace-nowrap">Total Bayar</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {golBreakdown.map((g) => {
                            const tarifList = Array.from(g.tarifSet).sort((a, b) => a - b);
                            const tarifLabel =
                              tarifList.length === 1
                                ? formatRupiah(tarifList[0])
                                : `${formatRupiah(tarifList[0])} – ${formatRupiah(tarifList[tarifList.length - 1])}`;
                            return (
                              <tr key={g.gol} className="hover:bg-slate-50">
                                <td className="px-4 py-2.5 whitespace-nowrap">
                                  <span className="font-mono font-semibold text-slate-900">{g.gol}</span>
                                  {g.label && (
                                    <span className="ml-2 text-slate-500">{g.label}</span>
                                  )}
                                </td>
                                <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-600 whitespace-nowrap">
                                  {tarifLabel}
                                </td>
                                <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-700 whitespace-nowrap">
                                  {formatAngka(g.count)}
                                </td>
                                <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-800 whitespace-nowrap">
                                  {formatAngka(g.pemakaian)} m³
                                </td>
                                <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-700 whitespace-nowrap">
                                  {formatRupiah(g.biayaAir)}
                                </td>
                                <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-600 whitespace-nowrap">
                                  {formatRupiah(g.lampu)}
                                </td>
                                <td className="px-3 py-2.5 font-mono tabular-nums text-right text-slate-600 whitespace-nowrap">
                                  {formatRupiah(g.admin)}
                                </td>
                                <td className="px-3 py-2.5 font-mono tabular-nums text-right font-medium text-sky-700 whitespace-nowrap">
                                  {formatRupiah(g.tagihan)}
                                </td>
                                <td className={`px-3 py-2.5 font-mono tabular-nums text-right whitespace-nowrap ${g.tunggakan > 0 ? 'text-red-700 font-medium' : 'text-slate-400'}`}>
                                  {formatRupiah(g.tunggakan)}
                                </td>
                                <td className="px-4 py-2.5 font-mono tabular-nums text-right font-semibold text-slate-900 whitespace-nowrap">
                                  {formatRupiah(g.totalBayar)}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                        <tfoot className="bg-slate-50 border-t border-slate-200 font-semibold text-slate-900">
                          <tr>
                            <td className="px-4 py-2.5" colSpan={2}>
                              Total Keseluruhan
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right whitespace-nowrap">
                              {formatAngka(golBreakdown.reduce((s, g) => s + g.count, 0))}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right whitespace-nowrap">
                              {formatAngka(golBreakdown.reduce((s, g) => s + g.pemakaian, 0))} m³
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right whitespace-nowrap">
                              {formatRupiah(golBreakdown.reduce((s, g) => s + g.biayaAir, 0))}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right whitespace-nowrap">
                              {formatRupiah(golBreakdown.reduce((s, g) => s + g.lampu, 0))}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right whitespace-nowrap">
                              {formatRupiah(golBreakdown.reduce((s, g) => s + g.admin, 0))}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right text-sky-700 whitespace-nowrap">
                              {formatRupiah(golBreakdown.reduce((s, g) => s + g.tagihan, 0))}
                            </td>
                            <td className="px-3 py-2.5 font-mono tabular-nums text-right text-red-700 whitespace-nowrap">
                              {formatRupiah(golBreakdown.reduce((s, g) => s + g.tunggakan, 0))}
                            </td>
                            <td className="px-4 py-2.5 font-mono tabular-nums text-right whitespace-nowrap">
                              {formatRupiah(golBreakdown.reduce((s, g) => s + g.totalBayar, 0))}
                            </td>
                          </tr>
                        </tfoot>
                      </table>
                    </div>
                  )}
                </section>
              )}

              {/* Filters toolbar */}
              <div className="bg-white border border-slate-200 rounded-xl p-4 flex flex-wrap items-center gap-3">
                <div className="relative flex-1 min-w-[200px]">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={search}
                    onChange={(e) => setSearch(e.target.value)}
                    placeholder="Cari No, Nama, Alamat, Gol, atau Periode..."
                    className="w-full pl-9 pr-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                  />
                </div>

                <select
                  value={filterPeriode}
                  onChange={(e) => setFilterPeriode(e.target.value)}
                  className="px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                >
                  <option value="">Semua Periode</option>
                  {periods.map((p) => (
                    <option key={p} value={p}>
                      {p}
                    </option>
                  ))}
                </select>

                <select
                  value={filterGol}
                  onChange={(e) => setFilterGol(e.target.value)}
                  className="px-3 py-2 text-sm bg-white border border-slate-300 rounded-lg focus:outline-none focus:border-sky-700"
                >
                  <option value="">Semua Gol</option>
                  {golOptions.map((g) => (
                    <option key={g} value={g}>
                      Gol {g}
                    </option>
                  ))}
                </select>

                <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg overflow-x-auto">
                  {(
                    [
                      { id: 'all', label: 'Semua' },
                      { id: 'belum', label: 'Belum Lunas' },
                      { id: 'lunas', label: 'Lunas' },
                      { id: 'tercatat', label: 'Tercatat' },
                      { id: 'kosong', label: 'Kosong' },
                    ] as const
                  ).map((st) => (
                    <button
                      key={st.id}
                      type="button"
                      onClick={() => setFilterStatus(st.id)}
                      className={`px-3 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                        filterStatus === st.id
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {st.label}
                    </button>
                  ))}
                </div>
              </div>

              {/* Batch selection bar */}
              {selectedIds.size > 0 && (
                <div className="flex flex-wrap items-center justify-between gap-3 px-4 py-3 bg-sky-50 border border-sky-200 rounded-xl text-sm">
                  <span className="font-medium text-sky-900">
                    {selectedIds.size} baris dipilih
                  </span>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={() => handleOpenReceiptFor(Array.from(selectedIds))}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 whitespace-nowrap"
                    >
                      <Printer className="w-3.5 h-3.5" />
                      Cetak Struk Terpilih
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        setConfirmDeleteTarget({
                          ids: Array.from(selectedIds),
                          label: `${selectedIds.size} data pelanggan terpilih`,
                        })
                      }
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-red-700 bg-white border border-red-200 rounded-lg hover:bg-red-50 whitespace-nowrap"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      Hapus Terpilih
                    </button>
                    <button
                      type="button"
                      onClick={() => setSelectedIds(new Set())}
                      className="px-2.5 py-1.5 text-xs text-slate-600 hover:text-slate-900"
                    >
                      Batal
                    </button>
                  </div>
                </div>
              )}

              {/* Data Table */}
              <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                {loadingData ? (
                  <div className="p-6 space-y-3">
                    {Array.from({ length: 6 }).map((_, idx) => (
                      <div key={idx} className="h-9 bg-slate-100 rounded animate-pulse" />
                    ))}
                  </div>
                ) : records.length === 0 ? (
                  <div className="p-12 text-center max-w-lg mx-auto">
                    <Database className="w-10 h-10 text-slate-300 mx-auto mb-3" />
                    <h2 className="text-base font-semibold text-slate-900">
                      Database DATA2025 masih kosong
                    </h2>
                    <p className="text-sm text-slate-500 mt-1.5 mb-6 leading-relaxed">
                      Tambahkan data pelanggan pertama, unggah file Excel (.xlsm/.xlsx/.xls), atau
                      muat 8 contoh data untuk mencoba fitur cetak struk dan kontrol meteran.
                    </p>
                    <div className="flex flex-wrap items-center justify-center gap-3">
                      <button
                        type="button"
                        onClick={() => {
                          setModalMode('create');
                          setEditingRecord(null);
                          setModalOpen(true);
                        }}
                        className="inline-flex items-center gap-2 px-4 py-2 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 whitespace-nowrap"
                      >
                        <Plus className="w-4 h-4" />
                        Tambah Data
                      </button>
                      <button
                        type="button"
                        onClick={() => setActiveTab('import')}
                        className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 whitespace-nowrap"
                      >
                        <FileSpreadsheet className="w-4 h-4" />
                        Impor Excel
                      </button>
                      <button
                        type="button"
                        onClick={handleSeedSample}
                        disabled={seeding}
                        className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-sky-800 bg-sky-50 border border-sky-200 rounded-lg hover:bg-sky-100 disabled:opacity-60 whitespace-nowrap"
                      >
                        <Table2 className="w-4 h-4" />
                        {seeding ? 'Memuat...' : 'Muat Contoh Data (8)'}
                      </button>
                    </div>
                  </div>
                ) : filteredRecords.length === 0 ? (
                  <div className="p-10 text-center">
                    <p className="text-sm font-medium text-slate-900">
                      Tidak ada data yang cocok dengan filter saat ini.
                    </p>
                    <button
                      type="button"
                      onClick={() => {
                        setSearch('');
                        setFilterPeriode('');
                        setFilterGol('');
                        setFilterStatus('all');
                      }}
                      className="mt-3 text-xs font-semibold text-sky-700 hover:underline"
                    >
                      Reset semua filter
                    </button>
                  </div>
                ) : (
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs">
                      <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                        <tr>
                          <th className="px-3 py-3 w-10 text-center">
                            <input
                              type="checkbox"
                              checked={allVisibleSelected}
                              onChange={toggleSelectAll}
                              aria-label="Pilih semua baris"
                              className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                            />
                          </th>
                          <th className="px-3 py-3 text-left font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('no')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              No
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-left font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('nama')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              Nama
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-left font-medium whitespace-nowrap">Alamat</th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('meterAwal')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              Meter Awal
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('meterAkhir')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              Meter Akhir
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('pemakaian')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              Pemakaian
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-left font-medium whitespace-nowrap">Gol</th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">Tarif</th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">Lampu</th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">Admin</th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('tagihan')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              Tagihan
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('tunggakan')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              Tunggakan
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap">Total Bayar</th>
                          <th className="px-3 py-3 text-center font-medium whitespace-nowrap">Status</th>
                          <th className="px-3 py-3 text-left font-medium whitespace-nowrap">Terbilang</th>
                          <th className="px-3 py-3 text-left font-medium whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => handleSort('periode')}
                              className="inline-flex items-center gap-1 hover:text-slate-900"
                            >
                              Periode
                              <ArrowUpDown className="w-3 h-3" />
                            </button>
                          </th>
                          <th className="px-3 py-3 text-right font-medium whitespace-nowrap sticky right-0 bg-slate-50 border-l border-slate-200">
                            Aksi
                          </th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {visibleTableRecords.map((rec) => {
                          const isSelected = selectedIds.has(rec.id);
                          const prior = priorArrearsMap.get(rec.id) ?? {
                            unpaidPriorRecords: [],
                            monthCount: 0,
                            amount: 0,
                            isManualOnly: false,
                          };
                          const rowTotal = rec.tagihan + prior.amount;
                          return (
                            <tr
                              key={rec.id}
                              className={`h-10 transition-colors ${
                                isSelected ? 'bg-sky-50/60' : 'hover:bg-slate-50'
                              }`}
                            >
                              <td className="px-3 py-2 text-center">
                                <input
                                  type="checkbox"
                                  checked={isSelected}
                                  onChange={() => toggleSelect(rec.id)}
                                  aria-label={`Pilih ${rec.nama}`}
                                  className="rounded border-slate-300 text-sky-700 focus:ring-sky-700"
                                />
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-slate-700 whitespace-nowrap">
                                {rec.no}
                              </td>
                              <td className="px-3 py-2 font-medium text-slate-900 whitespace-nowrap">
                                {rec.nama}
                              </td>
                              <td className="px-3 py-2 text-slate-600 max-w-[180px] truncate" title={rec.alamat}>
                                {rec.alamat || '-'}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right text-slate-700 whitespace-nowrap">
                                {formatAngka(rec.meterAwal)}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right whitespace-nowrap">
                                {rec.meterAkhir === null ? (
                                  <span className="text-amber-700 font-sans text-[11px]">Kosong</span>
                                ) : (
                                  <span className="text-slate-900">{formatAngka(rec.meterAkhir)}</span>
                                )}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right text-slate-800 whitespace-nowrap">
                                {rec.meterAkhir === null ? '—' : `${formatAngka(rec.pemakaian)} m³`}
                              </td>
                              <td className="px-3 py-2 font-mono text-slate-700 whitespace-nowrap">
                                {rec.gol || '-'}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right text-slate-600 whitespace-nowrap">
                                {formatRupiah(rec.tarif)}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right text-slate-600 whitespace-nowrap">
                                {formatRupiah(rec.lampu)}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right text-slate-600 whitespace-nowrap">
                                {formatRupiah(rec.admin)}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right text-slate-900 whitespace-nowrap">
                                {rec.meterAkhir === null ? '—' : formatRupiah(rec.tagihan)}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums text-right whitespace-nowrap">
                                {prior.amount <= 0 ? (
                                  <span className="text-slate-400">Rp 0</span>
                                ) : (
                                  <span className="text-red-700 font-medium">
                                    {formatRupiah(prior.amount)}
                                    {prior.monthCount > 0 && !prior.isManualOnly && (
                                      <span className="ml-1 text-[10px] text-slate-500 font-sans font-normal">
                                        ({prior.monthCount} bln)
                                      </span>
                                    )}
                                  </span>
                                )}
                              </td>
                              <td className="px-3 py-2 font-mono tabular-nums font-semibold text-right text-slate-900 whitespace-nowrap">
                                {rec.meterAkhir === null && prior.amount === 0
                                  ? '—'
                                  : formatRupiah(rowTotal)}
                              </td>
                              <td className="px-3 py-2 text-center whitespace-nowrap">
                                <button
                                  type="button"
                                  onClick={() => handleToggleStatusBayar(rec)}
                                  title="Klik untuk ubah status Lunas / Belum Lunas"
                                  className={`px-2 py-0.5 text-[11px] font-medium rounded border transition-colors whitespace-nowrap ${
                                    rec.statusBayar === 'lunas'
                                      ? 'text-emerald-800 bg-emerald-50 border-emerald-200 hover:bg-emerald-100'
                                      : 'text-amber-800 bg-amber-50 border-amber-200 hover:bg-amber-100'
                                  }`}
                                >
                                  {rec.statusBayar === 'lunas' ? 'Lunas' : 'Belum'}
                                </button>
                              </td>
                              <td
                                className="px-3 py-2 text-slate-600 italic max-w-[210px] truncate"
                                title={rec.terbilang}
                              >
                                {rec.terbilang || '—'}
                              </td>
                              <td className="px-3 py-2 text-slate-700 whitespace-nowrap">
                                {rec.periode}
                              </td>
                              <td className="px-3 py-2 text-right whitespace-nowrap sticky right-0 bg-white border-l border-slate-100">
                                <div className="inline-flex items-center gap-1">
                                  <button
                                    type="button"
                                    onClick={() => handleOpenReceiptFor([rec.id])}
                                    title="Lihat & cetak struk"
                                    aria-label={`Struk ${rec.nama}`}
                                    className="p-1.5 text-slate-500 hover:text-sky-700 hover:bg-sky-50 rounded-md transition-colors"
                                  >
                                    <Printer className="w-3.5 h-3.5" />
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setModalMode('edit');
                                      setEditingRecord(rec);
                                      setModalOpen(true);
                                    }}
                                    title="Edit data"
                                    aria-label={`Edit ${rec.nama}`}
                                    className="p-1.5 text-slate-500 hover:text-slate-900 hover:bg-slate-100 rounded-md transition-colors"
                                  >
                                    <Pencil className="w-3.5 h-3.5" />
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setConfirmDeleteTarget({
                                        ids: [rec.id],
                                        label: `${rec.no} — ${rec.nama} (${rec.periode})`,
                                      })
                                    }
                                    title="Hapus data"
                                    aria-label={`Hapus ${rec.nama}`}
                                    className="p-1.5 text-slate-500 hover:text-red-600 hover:bg-red-50 rounded-md transition-colors"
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

                {filteredRecords.length > 0 && (
                  <div className="px-4 py-3 border-t border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
                    <div className="flex flex-wrap items-center gap-3">
                      <span>
                        Menampilkan{' '}
                        <strong className="text-slate-900 font-mono tabular-nums">
                          {tablePageSize <= 0 ? 1 : (safeTablePage - 1) * tablePageSize + 1}
                        </strong>
                        –
                        <strong className="text-slate-900 font-mono tabular-nums">
                          {tablePageSize <= 0
                            ? filteredRecords.length
                            : Math.min(safeTablePage * tablePageSize, filteredRecords.length)}
                        </strong>{' '}
                        dari{' '}
                        <strong className="text-slate-900 font-mono tabular-nums">
                          {filteredRecords.length}
                        </strong>{' '}
                        data
                      </span>
                      <label className="inline-flex items-center gap-1.5">
                        <span>Baris/hal:</span>
                        <select
                          value={tablePageSize}
                          onChange={(e) => setTablePageSize(Number(e.target.value))}
                          className="px-2 py-1 text-xs bg-white border border-slate-300 rounded-md focus:outline-none focus:border-sky-700"
                        >
                          <option value={50}>50</option>
                          <option value={100}>100</option>
                          <option value={200}>200</option>
                          <option value={0}>Semua</option>
                        </select>
                      </label>
                    </div>
                    {tablePageSize > 0 && totalTablePages > 1 && (
                      <div className="inline-flex items-center gap-1.5">
                        <button
                          type="button"
                          disabled={safeTablePage <= 1}
                          onClick={() => setTablePage((p) => Math.max(1, p - 1))}
                          className="px-2.5 py-1 rounded border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-40"
                        >
                          Sebelumnya
                        </button>
                        <span className="px-2 font-mono tabular-nums text-slate-800">
                          {safeTablePage} / {totalTablePages}
                        </span>
                        <button
                          type="button"
                          disabled={safeTablePage >= totalTablePages}
                          onClick={() => setTablePage((p) => Math.min(totalTablePages, p + 1))}
                          className="px-2.5 py-1 rounded border border-slate-300 bg-white text-slate-700 hover:bg-slate-50 disabled:opacity-40"
                        >
                          Berikutnya
                        </button>
                      </div>
                    )}
                  </div>
                )}
              </div>
            </div>
          )}

          {activeTab === 'import' && (
            <ExcelImportView
              existingRecords={records}
              settings={settings}
              syncConfig={syncConfig}
              syncingNow={syncingNow}
              syncError={syncError}
              onSaveSyncConfig={handleSaveSyncConfig}
              onRunSyncNow={() => runExcelSync(syncConfig, { force: true })}
              onImport={handleImportExcel}
              onGoToData={() => setActiveTab('data')}
            />
          )}

          {activeTab === 'kontrol' && (
            <ControlPreviewView
              records={records}
              periods={periods}
              settings={settings}
              onSaveNewPeriod={handleSaveControlPeriod}
            />
          )}

          {activeTab === 'tunggakan' && (
            <ArrearsSummaryView
              records={records}
              settings={settings}
              onPrintReceipt={(recordId) => handleOpenReceiptFor([recordId])}
              onMarkAllPaid={async (ids, customerName) => {
                await markRecordsPaidBatch(ids);
                setRecords((prev) =>
                  prev.map((item) =>
                    ids.includes(item.id) ? { ...item, statusBayar: 'lunas' } : item
                  )
                );
                showToast(`Semua tunggakan (${ids.length} bulan) untuk ${customerName} ditandai Lunas.`);
              }}
            />
          )}

          {activeTab === 'laporan' && (
            <ReportsView
              records={records}
              periods={periods}
              settings={settings}
              cashTransactions={cashTransactions}
              onCreateCash={async (input: CashTransactionInput) => {
                await createCashTransaction(input);
                const kas = await fetchAllCashTransactions();
                setCashTransactions(kas);
                showToast(
                  `${input.jenis === 'pemasukan' ? 'Pemasukan' : 'Pengeluaran'} berhasil disimpan.`
                );
              }}
              onUpdateCash={async (id: string, input: CashTransactionInput) => {
                await updateCashTransaction(id, input);
                const kas = await fetchAllCashTransactions();
                setCashTransactions(kas);
                showToast('Transaksi kas berhasil diperbarui.');
              }}
              onDeleteCash={async (id: string) => {
                await deleteCashTransaction(id);
                setCashTransactions((prev) => prev.filter((item) => item.id !== id));
                showToast('Transaksi kas berhasil dihapus.');
              }}
              onBatchCreateCash={async (inputs, onProgress) => {
                const count = await batchCreateCashTransactions(inputs, onProgress);
                const kas = await fetchAllCashTransactions();
                setCashTransactions(kas);
                showToast(`Berhasil mengunggah ${count} transaksi kas dari file Excel.`);
                return count;
              }}
              onImportMeterExcel={handleImportExcel}
            />
          )}

          {activeTab === 'struk' && (
            <ReceiptPrintView
              records={records}
              periods={periods}
              settings={settings}
              preselectedIds={receiptPreselected}
              onClearPreselection={() => setReceiptPreselected([])}
              onUpdateStatus={async (rec, status) => {
                try {
                  await updateStatusBayar(rec.id, status);
                  setRecords((prev) =>
                    prev.map((item) => (item.id === rec.id ? { ...item, statusBayar: status } : item))
                  );
                  showToast(
                    `${rec.nama} (${rec.periode}) ditandai ${status === 'lunas' ? 'Lunas' : 'Belum Lunas'}.`
                  );
                } catch (err) {
                  setDataError(
                    err instanceof Error ? err.message : 'Gagal memperbarui status pembayaran.'
                  );
                }
              }}
              onBatchUpdateStatus={async (ids, status) => {
                try {
                  await updateStatusBayarBatch(ids, status);
                  const idSet = new Set(ids);
                  setRecords((prev) =>
                    prev.map((item) => (idSet.has(item.id) ? { ...item, statusBayar: status } : item))
                  );
                  showToast(
                    `${ids.length} struk ditandai ${status === 'lunas' ? 'Lunas' : 'Belum Lunas'}.`
                  );
                } catch (err) {
                  setDataError(
                    err instanceof Error ? err.message : 'Gagal memperbarui status pembayaran.'
                  );
                }
              }}
            />
          )}

          {activeTab === 'pengaturan' && (
            <SettingsView settings={settings} onSave={handleSaveSettings} />
          )}
        </main>
      </div>

      {/* Add / Edit Record Modal */}
      <RecordModal
        open={modalOpen}
        mode={modalMode}
        initialRecord={editingRecord}
        settings={settings}
        suggestedNo={suggestedNo}
        defaultPeriode={filterPeriode || periods[0] || settings.periodeAktif}
        onClose={() => setModalOpen(false)}
        onSave={handleSaveRecord}
      />

      {/* Confirm Delete Modal */}
      {confirmDeleteTarget && (
        <div
          className="no-print fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white border border-slate-200 rounded-xl max-w-md w-full p-6 space-y-4">
            <h2 className="text-base font-semibold text-slate-900">
              {confirmDeleteTarget.isDeleteAll ? 'Konfirmasi Hapus Semua Data' : 'Konfirmasi Hapus Data'}
            </h2>
            <p className="text-sm text-slate-600 leading-relaxed">
              Yakin ingin menghapus <strong>{confirmDeleteTarget.label}</strong> dari database{' '}
              <span className="font-mono">DATA2025</span>? Tindakan ini tidak dapat dibatalkan.
            </p>
            {confirmDeleteTarget.isDeleteAll && (
              <label className="flex items-start gap-2.5 p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-800 cursor-pointer">
                <input
                  type="checkbox"
                  checked={deleteAllConfirmChecked}
                  onChange={(e) => setDeleteAllConfirmChecked(e.target.checked)}
                  className="mt-0.5 rounded border-red-300 text-red-600 focus:ring-red-600"
                />
                <span>
                  Saya mengerti seluruh data di database DATA2025 akan dihapus secara permanen.
                </span>
              </label>
            )}
            <div className="flex items-center justify-end gap-3 pt-2">
              <button
                type="button"
                disabled={deleting}
                onClick={() => {
                  setConfirmDeleteTarget(null);
                  setDeleteAllConfirmChecked(false);
                }}
                className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50"
              >
                Batal
              </button>
              <button
                type="button"
                disabled={deleting || (Boolean(confirmDeleteTarget.isDeleteAll) && !deleteAllConfirmChecked)}
                onClick={handleConfirmDelete}
                className="px-4 py-2 text-sm font-semibold text-white bg-red-600 rounded-lg hover:bg-red-700 disabled:opacity-60"
              >
                {deleting
                  ? 'Menghapus...'
                  : confirmDeleteTarget.isDeleteAll
                    ? 'Ya, Hapus Semua'
                    : 'Ya, Hapus'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
