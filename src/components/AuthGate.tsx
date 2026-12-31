import { useState } from 'react';
import { signInWithPopup } from 'firebase/auth';
import { Droplets, FileSpreadsheet, Printer, ClipboardCheck, ShieldCheck } from 'lucide-react';
import { auth, googleProvider } from '../firebase';

export function AuthGate() {
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handleLogin = async () => {
    setError(null);
    setLoading(true);
    try {
      await signInWithPopup(auth, googleProvider);
    } catch (err) {
      const code =
        typeof err === 'object' && err !== null && 'code' in err
          ? String((err as { code?: unknown }).code ?? '')
          : '';
      const msg = err instanceof Error ? err.message : '';
      if (code === 'auth/popup-closed-by-user' || msg.includes('popup-closed-by-user')) {
        setError('Jendela masuk ditutup sebelum selesai.');
      } else if (code === 'auth/cancelled-popup-request') {
        setError('Permintaan masuk dibatalkan karena jendela login sudah terbuka.');
      } else if (code === 'auth/popup-blocked') {
        setError('Pop-up login diblokir. Pastikan jendela pop-up diizinkan.');
      } else if (code === 'auth/unauthorized-domain') {
        setError(
          'Domain aplikasi belum diizinkan di Firebase Authentication (auth/unauthorized-domain).'
        );
      } else if (code === 'auth/network-request-failed') {
        setError('Koneksi internet bermasalah saat menghubungi Google. Periksa jaringan Anda.');
      } else {
        setError(
          `Tidak dapat masuk saat ini. Pastikan pop-up browser diizinkan.${code ? ` (${code})` : ''}`
        );
      }
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col lg:flex-row">
      {/* Left editorial panel */}
      <div className="flex-1 flex flex-col justify-between p-8 lg:p-16 bg-white border-b lg:border-b-0 lg:border-r border-slate-200">
        <div className="flex items-center gap-2.5 text-slate-900">
          <Droplets className="w-6 h-6 text-sky-700" />
          <span className="text-lg font-bold tracking-tight whitespace-nowrap">TirtaMeter</span>
        </div>

        <div className="max-w-xl my-12 lg:my-0">
          <p className="text-xs font-medium text-sky-700 tracking-wide mb-3">
            Database DATA2025 · Manajemen Rekening Air
          </p>
          <h1 className="text-3xl lg:text-4xl font-bold tracking-tight text-slate-900 leading-tight mb-5 [text-wrap:balance]">
            Pencatatan meter air lebih rapi, cepat, dan siap cetak.
          </h1>
          <p className="text-base text-slate-600 leading-relaxed mb-10">
            Kelola seluruh 13 kolom tagihan pelanggan mulai dari No, Nama, Meter Awal, Meter Akhir,
            Pemakaian, Tarif, Lampu, Admin, Tagihan, hingga Terbilang otomatis dalam satu tempat.
          </p>

          <div className="grid sm:grid-cols-2 gap-x-8 gap-y-6 border-t border-slate-200 pt-8">
            <div className="flex items-start gap-3">
              <FileSpreadsheet className="w-5 h-5 text-sky-700 shrink-0 mt-0.5" />
              <div>
                <h2 className="text-sm font-semibold text-slate-900">Impor Excel Lengkap</h2>
                <p className="text-xs text-slate-600 mt-1 leading-relaxed">
                  Mendukung file .xlsm, .xlsx, .xls, dan .csv langsung masuk ke DATA2025.
                </p>
              </div>
            </div>
            <div className="flex items-start gap-3">
              <ClipboardCheck className="w-5 h-5 text-sky-700 shrink-0 mt-0.5" />
              <div>
                <h2 className="text-sm font-semibold text-slate-900">Kontrol Meteran Otomatis</h2>
                <p className="text-xs text-slate-600 mt-1 leading-relaxed">
                  Meter awal diisi dari meter akhir periode lalu, meter akhir dikosongkan.
                </p>
              </div>
            </div>
            <div className="flex items-start gap-3">
              <Printer className="w-5 h-5 text-sky-700 shrink-0 mt-0.5" />
              <div>
                <h2 className="text-sm font-semibold text-slate-900">Cetak Struk Massal</h2>
                <p className="text-xs text-slate-600 mt-1 leading-relaxed">
                  Format kertas A4 (2 atau 4 struk) serta printer thermal 58mm dan 80mm.
                </p>
              </div>
            </div>
            <div className="flex items-start gap-3">
              <ShieldCheck className="w-5 h-5 text-sky-700 shrink-0 mt-0.5" />
              <div>
                <h2 className="text-sm font-semibold text-slate-900">Tersimpan Aman di Cloud</h2>
                <p className="text-xs text-slate-600 mt-1 leading-relaxed">
                  Data privat milik akun Anda dan tetap utuh saat berpindah periode baru.
                </p>
              </div>
            </div>
          </div>
        </div>

        <p className="text-xs text-slate-500">
          TirtaMeter DATA2025 · Sistem Administrasi Pencatatan Meter Air
        </p>
      </div>

      {/* Right sign-in panel */}
      <div className="w-full lg:w-[460px] shrink-0 flex items-center justify-center p-8 lg:p-12 bg-slate-50">
        <div className="w-full max-w-sm bg-white border border-slate-200 rounded-xl p-8">
          <h2 className="text-xl font-semibold text-slate-900 mb-2">Masuk ke Workspace</h2>
          <p className="text-sm text-slate-600 leading-relaxed mb-6">
            Gunakan akun Google Anda untuk membuka dan menyimpan database{' '}
            <span className="font-mono font-medium text-slate-900">DATA2025</span>.
          </p>

          {error && (
            <div className="mb-5 p-3 rounded-lg bg-red-50 border border-red-200 text-xs text-red-700 leading-relaxed">
              {error}
            </div>
          )}

          <button
            type="button"
            onClick={handleLogin}
            disabled={loading}
            className="w-full inline-flex items-center justify-center gap-3 px-4 py-3 text-sm font-semibold text-white bg-sky-700 rounded-lg hover:bg-sky-800 disabled:opacity-60 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-sky-700 whitespace-nowrap"
          >
            {loading ? (
              <span>Menghubungkan...</span>
            ) : (
              <>
                <svg className="w-4 h-4 shrink-0" viewBox="0 0 24 24" aria-hidden="true">
                  <path
                    fill="currentColor"
                    d="M21.35 11.1h-9.17v2.73h6.51c-.33 3.81-3.5 5.44-6.5 5.44C8.36 19.27 5 16.25 5 12c0-4.1 3.2-7.27 7.2-7.27 3.09 0 4.9 1.97 4.9 1.97L19 4.72S16.56 2 12.1 2C6.42 2 2.03 6.8 2.03 12c0 5.05 4.13 10 10.22 10 5.35 0 9.25-3.67 9.25-9.09 0-1.15-.15-1.81-.15-1.81z"
                  />
                </svg>
                <span>Masuk dengan Google</span>
              </>
            )}
          </button>

          <p className="text-xs text-slate-500 mt-5 leading-relaxed">
            Hanya Anda yang dapat membaca, mengimpor, dan mencetak catatan pelanggan milik akun ini.
          </p>
        </div>
      </div>
    </div>
  );
}
