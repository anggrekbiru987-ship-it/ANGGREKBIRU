import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  writeBatch,
  type Timestamp,
} from 'firebase/firestore';
import { auth, db, handleFirestoreError, OperationType } from '../firebase';
import {
  COLLECTION_CASH,
  COLLECTION_DATA2025,
  COLLECTION_SETTINGS,
  DEFAULT_SETTINGS_BASE,
  FIELD_LIMITS,
  type CashKind,
  type CashTransaction,
  type CashTransactionInput,
  type StatusBayar,
  type UtilitySettings,
  type WaterMeterInput,
  type WaterMeterRecord,
} from '../types';
import {
  clampAmount,
  comparePeriodeAsc,
  generateSafeDocId,
  hitungTagihan,
  sortByNo,
  terbilangRupiah,
} from '../utils/terbilang';

function getCurrentUid(): string {
  const uid = auth.currentUser?.uid;
  if (!uid) {
    throw new Error('Silakan login terlebih dahulu untuk mengakses database DATA2025.');
  }
  return uid;
}

function sanitizeString(value: unknown, maxLen: number, fallback = ''): string {
  const text = String(value ?? fallback).trim();
  return text.slice(0, maxLen);
}

export function buildValidatedPayload(
  input: WaterMeterInput,
  ownerId: string,
  options?: { autoCalculate?: boolean }
) {
  const autoCalculate = options?.autoCalculate ?? true;
  const no = sanitizeString(input.no, FIELD_LIMITS.no, '001') || '001';
  const nama = sanitizeString(input.nama, FIELD_LIMITS.nama, 'Pelanggan') || 'Pelanggan';
  const alamat = sanitizeString(input.alamat, FIELD_LIMITS.alamat, '');
  const gol = sanitizeString(input.gol, FIELD_LIMITS.gol, 'R1') || 'R1';
  const periode = sanitizeString(input.periode, FIELD_LIMITS.periode, 'Januari 2025') || 'Januari 2025';
  const meterAwal = clampAmount(input.meterAwal);
  const meterAkhir =
    input.meterAkhir === null || input.meterAkhir === undefined
      ? null
      : clampAmount(input.meterAkhir);
  const tarif = clampAmount(input.tarif);
  const lampu = clampAmount(input.lampu);
  const admin = clampAmount(input.admin);
  const tunggakan = clampAmount(input.tunggakan ?? 0);
  const statusBayar: StatusBayar = input.statusBayar === 'lunas' ? 'lunas' : 'belum';

  const calc = hitungTagihan({ meterAwal, meterAkhir, tarif, lampu, admin, tunggakan });

  const pemakaian =
    autoCalculate || input.pemakaian === undefined
      ? calc.pemakaian
      : clampAmount(input.pemakaian);

  const tagihan =
    autoCalculate || input.tagihan === undefined
      ? calc.tagihan
      : clampAmount(input.tagihan);

  const totalBayar = Math.min(FIELD_LIMITS.maxAmount, Math.round(tagihan + tunggakan));

  const terbilang =
    meterAkhir === null && tunggakan === 0 && autoCalculate
      ? ''
      : sanitizeString(
          autoCalculate || !input.terbilang
            ? totalBayar > 0
              ? terbilangRupiah(totalBayar)
              : ''
            : input.terbilang,
          FIELD_LIMITS.terbilang
        );

  return {
    ownerId,
    no,
    nama,
    alamat,
    meterAwal,
    meterAkhir,
    pemakaian,
    gol,
    tarif,
    lampu,
    admin,
    tagihan,
    tunggakan,
    statusBayar,
    terbilang,
    periode,
  };
}

export async function fetchAllRecords(): Promise<WaterMeterRecord[]> {
  const uid = getCurrentUid();
  try {
    const q = query(
      collection(db, COLLECTION_DATA2025),
      where('ownerId', '==', uid),
      limit(1500)
    );
    const snap = await getDocs(q);
    const items: WaterMeterRecord[] = [];
    snap.forEach((docSnap) => {
      const data = docSnap.data();
      items.push({
        id: docSnap.id,
        ownerId: String(data.ownerId ?? uid),
        no: String(data.no ?? ''),
        nama: String(data.nama ?? ''),
        alamat: String(data.alamat ?? ''),
        meterAwal: Number(data.meterAwal ?? 0),
        meterAkhir: data.meterAkhir === null || data.meterAkhir === undefined ? null : Number(data.meterAkhir),
        pemakaian: Number(data.pemakaian ?? 0),
        gol: String(data.gol ?? ''),
        tarif: Number(data.tarif ?? 0),
        lampu: Number(data.lampu ?? 0),
        admin: Number(data.admin ?? 0),
        tagihan: Number(data.tagihan ?? 0),
        tunggakan: Number(data.tunggakan ?? 0),
        statusBayar: data.statusBayar === 'lunas' ? 'lunas' : 'belum',
        terbilang: String(data.terbilang ?? ''),
        periode: String(data.periode ?? ''),
        createdAt: (data.createdAt as Timestamp | null) ?? null,
        updatedAt: (data.updatedAt as Timestamp | null) ?? null,
      });
    });
    return items.sort((a, b) => {
      const pCmp = comparePeriodeAsc(b.periode, a.periode);
      return pCmp !== 0 ? pCmp : sortByNo(a, b);
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, COLLECTION_DATA2025);
  }
}

export async function createRecord(
  input: WaterMeterInput,
  autoCalculate = true
): Promise<string> {
  const uid = getCurrentUid();
  const id = generateSafeDocId('air');
  const path = `${COLLECTION_DATA2025}/${id}`;
  try {
    const payload = buildValidatedPayload(input, uid, { autoCalculate });
    await setDoc(doc(db, COLLECTION_DATA2025, id), {
      ...payload,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    return id;
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, path);
  }
}

export async function updateRecord(
  id: string,
  input: WaterMeterInput,
  autoCalculate = true
): Promise<void> {
  const uid = getCurrentUid();
  const path = `${COLLECTION_DATA2025}/${id}`;
  try {
    const payload = buildValidatedPayload(input, uid, { autoCalculate });
    const { ownerId: _owner, ...updatable } = payload;
    await updateDoc(doc(db, COLLECTION_DATA2025, id), {
      ...updatable,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function updateQuickMeterAkhir(
  record: WaterMeterRecord,
  meterAkhirBaru: number | null
): Promise<void> {
  const path = `${COLLECTION_DATA2025}/${record.id}`;
  try {
    const calc = hitungTagihan({
      meterAwal: record.meterAwal,
      meterAkhir: meterAkhirBaru,
      tarif: record.tarif,
      lampu: record.lampu,
      admin: record.admin,
      tunggakan: record.tunggakan,
    });
    await updateDoc(doc(db, COLLECTION_DATA2025, record.id), {
      meterAkhir: meterAkhirBaru === null ? null : clampAmount(meterAkhirBaru),
      pemakaian: calc.pemakaian,
      tagihan: calc.tagihan,
      tunggakan: record.tunggakan,
      terbilang: calc.terbilang,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function updateStatusBayar(
  id: string,
  statusBayar: StatusBayar
): Promise<void> {
  const path = `${COLLECTION_DATA2025}/${id}`;
  try {
    await updateDoc(doc(db, COLLECTION_DATA2025, id), {
      statusBayar,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function updateStatusBayarBatch(
  ids: string[],
  statusBayar: StatusBayar
): Promise<void> {
  if (ids.length === 0) return;
  const chunkSize = 400;
  try {
    for (let i = 0; i < ids.length; i += chunkSize) {
      const slice = ids.slice(i, i + chunkSize);
      const batch = writeBatch(db);
      for (const id of slice) {
        batch.update(doc(db, COLLECTION_DATA2025, id), {
          statusBayar,
          updatedAt: serverTimestamp(),
        });
      }
      await batch.commit();
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, COLLECTION_DATA2025);
  }
}

export async function markRecordsPaidBatch(ids: string[]): Promise<void> {
  await updateStatusBayarBatch(ids, 'lunas');
}

export async function deleteRecord(id: string): Promise<void> {
  const path = `${COLLECTION_DATA2025}/${id}`;
  try {
    await deleteDoc(doc(db, COLLECTION_DATA2025, id));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export async function deleteRecordsBatch(
  ids: string[],
  onProgress?: (done: number, total: number) => void
): Promise<void> {
  const chunkSize = 400;
  let done = 0;
  try {
    for (let i = 0; i < ids.length; i += chunkSize) {
      const slice = ids.slice(i, i + chunkSize);
      const batch = writeBatch(db);
      for (const id of slice) {
        batch.delete(doc(db, COLLECTION_DATA2025, id));
      }
      await batch.commit();
      done += slice.length;
      onProgress?.(done, ids.length);
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, COLLECTION_DATA2025);
  }
}

export async function batchCreateRecords(
  inputs: WaterMeterInput[],
  options?: {
    autoCalculate?: boolean;
    onProgress?: (done: number, total: number) => void;
  }
): Promise<number> {
  const uid = getCurrentUid();
  const autoCalculate = options?.autoCalculate ?? true;
  const chunkSize = 350;
  let done = 0;

  try {
    for (let i = 0; i < inputs.length; i += chunkSize) {
      const slice = inputs.slice(i, i + chunkSize);
      const batch = writeBatch(db);
      for (const input of slice) {
        const id = generateSafeDocId('air');
        const payload = buildValidatedPayload(input, uid, { autoCalculate });
        batch.set(doc(db, COLLECTION_DATA2025, id), {
          ...payload,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
      await batch.commit();
      done += slice.length;
      options?.onProgress?.(done, inputs.length);
    }
    return done;
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, COLLECTION_DATA2025);
  }
}

export async function replacePeriodRecords(
  periodesToReplace: string[],
  existingRecords: WaterMeterRecord[],
  newInputs: WaterMeterInput[],
  options?: {
    autoCalculate?: boolean;
    onProgress?: (done: number, total: number) => void;
  }
): Promise<number> {
  const normalized = new Set(periodesToReplace.map((p) => p.trim().toLowerCase()));
  const toDelete = existingRecords
    .filter((r) => normalized.has(r.periode.trim().toLowerCase()))
    .map((r) => r.id);

  if (toDelete.length > 0) {
    await deleteRecordsBatch(toDelete);
  }
  return batchCreateRecords(newInputs, options);
}

export async function loadSettings(): Promise<UtilitySettings> {
  const uid = getCurrentUid();
  const path = `${COLLECTION_SETTINGS}/${uid}`;
  try {
    const snap = await getDoc(doc(db, COLLECTION_SETTINGS, uid));
    if (!snap.exists()) {
      return {
        ownerId: uid,
        ...DEFAULT_SETTINGS_BASE,
        updatedAt: null,
      };
    }
    const data = snap.data();
    return {
      ownerId: uid,
      namaInstansi: String(data.namaInstansi ?? DEFAULT_SETTINGS_BASE.namaInstansi),
      alamatKantor: String(data.alamatKantor ?? DEFAULT_SETTINGS_BASE.alamatKantor),
      telepon: String(data.telepon ?? DEFAULT_SETTINGS_BASE.telepon),
      kota: String(data.kota ?? DEFAULT_SETTINGS_BASE.kota),
      namaPetugas:
        data.namaPetugas !== undefined && data.namaPetugas !== null
          ? String(data.namaPetugas)
          : DEFAULT_SETTINGS_BASE.namaPetugas,
      catatanStruk: String(data.catatanStruk ?? DEFAULT_SETTINGS_BASE.catatanStruk),
      catatanStruk2: String(data.catatanStruk2 ?? DEFAULT_SETTINGS_BASE.catatanStruk2),
      periodeAktif: String(data.periodeAktif ?? DEFAULT_SETTINGS_BASE.periodeAktif),
      tarifGolongan: Array.isArray(data.tarifGolongan)
        ? data.tarifGolongan.slice(0, FIELD_LIMITS.maxTarifItems).map((item) => ({
            gol: String(item.gol ?? 'R1'),
            label: String(item.label ?? ''),
            tarif: Number(item.tarif ?? 2500),
          }))
        : DEFAULT_SETTINGS_BASE.tarifGolongan,
      defaultLampu: Number(data.defaultLampu ?? DEFAULT_SETTINGS_BASE.defaultLampu),
      defaultAdmin: Number(data.defaultAdmin ?? DEFAULT_SETTINGS_BASE.defaultAdmin),
      updatedAt: (data.updatedAt as Timestamp | null) ?? null,
    };
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

export async function saveSettings(
  settings: Omit<UtilitySettings, 'ownerId' | 'updatedAt'>
): Promise<void> {
  const uid = getCurrentUid();
  const path = `${COLLECTION_SETTINGS}/${uid}`;
  try {
    const sanitizedTarif = settings.tarifGolongan
      .filter((t) => t.gol.trim().length > 0)
      .slice(0, FIELD_LIMITS.maxTarifItems)
      .map((t) => ({
        gol: sanitizeString(t.gol, FIELD_LIMITS.gol, 'R1'),
        label: sanitizeString(t.label, 80, ''),
        tarif: clampAmount(t.tarif),
      }));

    await setDoc(doc(db, COLLECTION_SETTINGS, uid), {
      ownerId: uid,
      namaInstansi: sanitizeString(settings.namaInstansi, FIELD_LIMITS.namaInstansi, 'Pengelola Air Bersih') || 'Pengelola Air Bersih',
      alamatKantor: sanitizeString(settings.alamatKantor, FIELD_LIMITS.alamatKantor, ''),
      telepon: sanitizeString(settings.telepon, FIELD_LIMITS.telepon, ''),
      kota: sanitizeString(settings.kota, FIELD_LIMITS.kota, ''),
      namaPetugas: sanitizeString(settings.namaPetugas, FIELD_LIMITS.namaPetugas, ''),
      catatanStruk: sanitizeString(settings.catatanStruk, FIELD_LIMITS.catatanStruk, ''),
      catatanStruk2: sanitizeString(settings.catatanStruk2, FIELD_LIMITS.catatanStruk2, ''),
      periodeAktif: sanitizeString(settings.periodeAktif, FIELD_LIMITS.periode, 'Januari 2025'),
      tarifGolongan: sanitizedTarif,
      defaultLampu: clampAmount(settings.defaultLampu),
      defaultAdmin: clampAmount(settings.defaultAdmin),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

const DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/;

function sanitizeCashPayload(input: CashTransactionInput, ownerId: string) {
  const today = new Date();
  const fallbackDate = `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`;
  const rawDate = String(input.tanggal ?? '').trim();
  const tanggal = DATE_PATTERN.test(rawDate) ? rawDate : fallbackDate;
  const jenis: CashKind = input.jenis === 'pengeluaran' ? 'pengeluaran' : 'pemasukan';
  const kategori = sanitizeString(input.kategori, FIELD_LIMITS.cashKategori, 'Lain-lain') || 'Lain-lain';
  const keterangan = sanitizeString(input.keterangan, FIELD_LIMITS.cashKeterangan, '-') || '-';
  const qty = input.qty !== undefined && Number.isFinite(input.qty) && input.qty >= 0 ? clampAmount(input.qty) : 1;
  const hargaSatuan =
    input.hargaSatuan !== undefined && Number.isFinite(input.hargaSatuan) && input.hargaSatuan >= 0
      ? clampAmount(input.hargaSatuan)
      : clampAmount(input.jumlah);
  const computedTotal = Math.round(qty * hargaSatuan);
  const jumlah = clampAmount(input.jumlah > 0 ? input.jumlah : computedTotal);
  const periode = sanitizeString(input.periode, FIELD_LIMITS.periode, 'Januari 2025') || 'Januari 2025';
  return { ownerId, tanggal, jenis, kategori, keterangan, qty, hargaSatuan, jumlah, periode };
}

export async function fetchAllCashTransactions(): Promise<CashTransaction[]> {
  const uid = getCurrentUid();
  try {
    const q = query(
      collection(db, COLLECTION_CASH),
      where('ownerId', '==', uid),
      limit(1500)
    );
    const snap = await getDocs(q);
    const items: CashTransaction[] = [];
    snap.forEach((docSnap) => {
      const data = docSnap.data();
      const jumlah = Number(data.jumlah ?? 0);
      const qty = data.qty !== undefined && data.qty !== null ? Number(data.qty) : 1;
      const hargaSatuan =
        data.hargaSatuan !== undefined && data.hargaSatuan !== null
          ? Number(data.hargaSatuan)
          : qty > 0
            ? Math.round(jumlah / qty)
            : jumlah;
      items.push({
        id: docSnap.id,
        ownerId: String(data.ownerId ?? uid),
        tanggal: String(data.tanggal ?? ''),
        jenis: data.jenis === 'pengeluaran' ? 'pengeluaran' : 'pemasukan',
        kategori: String(data.kategori ?? 'Lain-lain'),
        keterangan: String(data.keterangan ?? ''),
        qty,
        hargaSatuan,
        jumlah,
        periode: String(data.periode ?? ''),
        createdAt: (data.createdAt as Timestamp | null) ?? null,
        updatedAt: (data.updatedAt as Timestamp | null) ?? null,
      });
    });
    return items.sort((a, b) => {
      const cmpDate = b.tanggal.localeCompare(a.tanggal);
      if (cmpDate !== 0) return cmpDate;
      return b.id.localeCompare(a.id);
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, COLLECTION_CASH);
  }
}

export async function createCashTransaction(input: CashTransactionInput): Promise<string> {
  const uid = getCurrentUid();
  const docId = generateSafeDocId('kas');
  const path = `${COLLECTION_CASH}/${docId}`;
  try {
    const payload = sanitizeCashPayload(input, uid);
    await setDoc(doc(db, COLLECTION_CASH, docId), {
      ...payload,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    return docId;
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, path);
  }
}

export async function updateCashTransaction(id: string, input: CashTransactionInput): Promise<void> {
  const uid = getCurrentUid();
  const path = `${COLLECTION_CASH}/${id}`;
  try {
    const payload = sanitizeCashPayload(input, uid);
    await updateDoc(doc(db, COLLECTION_CASH, id), {
      tanggal: payload.tanggal,
      jenis: payload.jenis,
      kategori: payload.kategori,
      keterangan: payload.keterangan,
      qty: payload.qty,
      hargaSatuan: payload.hargaSatuan,
      jumlah: payload.jumlah,
      periode: payload.periode,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function deleteCashTransaction(id: string): Promise<void> {
  getCurrentUid();
  const path = `${COLLECTION_CASH}/${id}`;
  try {
    await deleteDoc(doc(db, COLLECTION_CASH, id));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export async function batchCreateCashTransactions(
  inputs: CashTransactionInput[],
  onProgress?: (done: number, total: number) => void
): Promise<number> {
  const uid = getCurrentUid();
  if (inputs.length === 0) return 0;
  const chunkSize = 350;
  let done = 0;

  try {
    for (let i = 0; i < inputs.length; i += chunkSize) {
      const slice = inputs.slice(i, i + chunkSize);
      const batch = writeBatch(db);
      for (const input of slice) {
        const docId = generateSafeDocId('kas');
        const payload = sanitizeCashPayload(input, uid);
        batch.set(doc(db, COLLECTION_CASH, docId), {
          ...payload,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      }
      await batch.commit();
      done += slice.length;
      onProgress?.(done, inputs.length);
    }
    return done;
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, COLLECTION_CASH);
  }
}

export const SAMPLE_DATA_2025: WaterMeterInput[] = [
  {
    no: '001',
    nama: 'Ahmad Suryadi',
    alamat: 'RT 01 / RW 01 No. 04',
    meterAwal: 120,
    meterAkhir: 138,
    gol: 'R1',
    tarif: 2500,
    lampu: 5000,
    admin: 3000,
    tunggakan: 0,
    statusBayar: 'lunas',
    periode: 'Januari 2025',
  },
  {
    no: '002',
    nama: 'Siti Aminah',
    alamat: 'RT 01 / RW 01 No. 09',
    meterAwal: 85,
    meterAkhir: 99,
    gol: 'R1',
    tarif: 2500,
    lampu: 5000,
    admin: 3000,
    tunggakan: 38000,
    statusBayar: 'belum',
    periode: 'Januari 2025',
  },
  {
    no: '003',
    nama: 'Budi Santoso',
    alamat: 'RT 02 / RW 01 No. 12',
    meterAwal: 210,
    meterAkhir: 234,
    gol: 'R2',
    tarif: 3000,
    lampu: 5000,
    admin: 3000,
    tunggakan: 0,
    statusBayar: 'belum',
    periode: 'Januari 2025',
  },
  {
    no: '004',
    nama: 'Mushola Al-Ikhlas',
    alamat: 'RT 02 / RW 01 No. 01',
    meterAwal: 340,
    meterAkhir: 356,
    gol: 'S1',
    tarif: 1500,
    lampu: 0,
    admin: 2000,
    tunggakan: 0,
    statusBayar: 'lunas',
    periode: 'Januari 2025',
  },
  {
    no: '005',
    nama: 'Warung Barokah',
    alamat: 'RT 03 / RW 01 No. 07',
    meterAwal: 415,
    meterAkhir: 448,
    gol: 'N1',
    tarif: 4000,
    lampu: 7000,
    admin: 5000,
    tunggakan: 95000,
    statusBayar: 'belum',
    periode: 'Januari 2025',
  },
  {
    no: '006',
    nama: 'Dewi Kartika',
    alamat: 'RT 03 / RW 02 No. 15',
    meterAwal: 64,
    meterAkhir: 79,
    gol: 'R1',
    tarif: 2500,
    lampu: 5000,
    admin: 3000,
    tunggakan: 0,
    statusBayar: 'belum',
    periode: 'Januari 2025',
  },
  {
    no: '007',
    nama: 'Hendra Wijaya',
    alamat: 'RT 04 / RW 02 No. 03',
    meterAwal: 172,
    meterAkhir: 190,
    gol: 'R2',
    tarif: 3000,
    lampu: 5000,
    admin: 3000,
    tunggakan: 0,
    statusBayar: 'lunas',
    periode: 'Januari 2025',
  },
  {
    no: '008',
    nama: 'Nurul Hidayah',
    alamat: 'RT 04 / RW 02 No. 11',
    meterAwal: 98,
    meterAkhir: 112,
    gol: 'R1',
    tarif: 2500,
    lampu: 5000,
    admin: 3000,
    tunggakan: 43000,
    statusBayar: 'belum',
    periode: 'Januari 2025',
  },
];
