import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Loader2,
  RotateCcw,
  ShieldCheck,
  Trash2,
} from 'lucide-react';
import type { AppDataSnapshot, UserProfile } from '../types/edulog';

interface ResetDataViewProps {
  user: UserProfile;
  mode: 'cloud' | 'demo';
  online: boolean;
  snapshot: AppDataSnapshot;
  onResetTeacherData: (
    onProgress?: (label: string, deleted: number) => void,
  ) => Promise<void>;
}

export function ResetDataView({
  user,
  mode,
  online,
  snapshot,
  onResetTeacherData,
}: ResetDataViewProps) {
  const [confirmText, setConfirmText] = useState('');
  const [resetting, setResetting] = useState(false);
  const [progressText, setProgressText] = useState('');

  const counts = useMemo(() => {
    const uid = user.uid;
    return [
      { label: 'Kelas', count: snapshot.classes.filter((c) => c.ownerId === uid).length },
      { label: 'Siswa', count: snapshot.students.filter((s) => s.ownerId === uid).length },
      { label: 'Kehadiran', count: snapshot.attendance.filter((a) => a.ownerId === uid).length },
      { label: 'Nilai', count: snapshot.grades.filter((g) => g.ownerId === uid).length },
      { label: 'Jurnal & Refleksi', count: snapshot.journals.filter((j) => j.ownerId === uid).length },
      {
        label: 'TP & Materi',
        count:
          snapshot.learningObjectives.filter((t) => t.ownerId === uid).length +
          (snapshot.learningMaterials || []).filter((m) => m.ownerId === uid).length,
      },
      {
        label: 'Kalender & Minggu Efektif',
        count:
          (snapshot.teacherCalendarEvents || []).filter((e) => e.ownerId === uid).length +
          (snapshot.effectiveWeeks || []).filter((w) => w.ownerId === uid).length,
      },
      {
        label: 'CP/TP/ATP & Pemetaan',
        count:
          (snapshot.curriculumPlans || []).filter((p) => p.ownerId === uid).length +
          (snapshot.tpAtpMappings || []).filter((m) => m.ownerId === uid).length,
      },
      {
        label: 'RPP / Modul Ajar',
        count: (snapshot.lessonPlans || []).filter((p) => p.ownerId === uid).length,
      },
      {
        label: 'Jadwal Pribadi',
        count: (snapshot.teachingSchedules || []).filter(
          (s) => s.isOfficial !== true && s.ownerId === uid,
        ).length,
      },
      {
        label: 'Template & Arsip Dokumen',
        count:
          (snapshot.documentTemplates || []).filter((t) => t.ownerId === uid).length +
          (snapshot.adminArchives || []).filter((a) => a.ownerId === uid).length,
      },
    ];
  }, [snapshot, user.uid]);

  const totalItems = counts.reduce((acc, item) => acc + item.count, 0);
  const canConfirm = confirmText.trim().toUpperCase() === 'RESET';
  const offlineBlocked = mode === 'cloud' && !online;

  const handleSubmit = async () => {
    if (!canConfirm || resetting || offlineBlocked) return;
    setResetting(true);
    setProgressText('Menyiapkan penghapusan data...');
    try {
      await onResetTeacherData((label, deleted) => {
        setProgressText(`Menghapus ${label}... (${deleted} data terhapus)`);
      });
      setConfirmText('');
      setProgressText('');
    } finally {
      setResetting(false);
    }
  };

  return (
    <div className="space-y-6 max-w-4xl">
      {/* Header Banner */}
      <div className="rounded-2xl border border-rose-200 dark:border-rose-900/60 bg-gradient-to-br from-rose-50 via-white to-amber-50 dark:from-rose-950/40 dark:via-slate-900 dark:to-amber-950/20 p-5 sm:p-6">
        <div className="flex items-start gap-4">
          <div className="w-11 h-11 rounded-2xl bg-rose-600 text-white flex items-center justify-center shrink-0 shadow-sm">
            <RotateCcw className="w-5 h-5" />
          </div>
          <div className="space-y-1.5 min-w-0">
            <h2 className="font-display text-lg sm:text-xl font-bold text-slate-900 dark:text-white">
              Reset Data Guru
            </h2>
            <p className="text-xs sm:text-sm text-slate-600 dark:text-slate-300 leading-relaxed">
              Gunakan fitur ini untuk menghapus seluruh data yang sudah Anda isi pada akun{' '}
              <strong className="text-slate-900 dark:text-white">{user.fullName}</strong> agar
              aplikasi kembali bersih seperti baru/awal lagi.
            </p>
          </div>
        </div>
      </div>

      {/* Ringkasan Data yang Akan Dihapus */}
      <div className="bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-800 rounded-2xl overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-100 dark:border-slate-800 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2 text-sm font-bold text-slate-900 dark:text-white">
            <Trash2 className="w-4 h-4 text-rose-500" />
            Data yang Akan Dihapus
          </div>
          <span className="text-xs font-semibold tabular-nums px-2.5 py-1 rounded-full bg-rose-50 dark:bg-rose-950/40 text-rose-600 dark:text-rose-400">
            {totalItems} data
          </span>
        </div>
        <div className="p-4 sm:p-5 grid grid-cols-2 sm:grid-cols-3 gap-3">
          {counts.map((item) => (
            <div
              key={item.label}
              className="rounded-xl border border-slate-100 dark:border-slate-800 bg-slate-50/70 dark:bg-slate-800/40 px-3.5 py-2.5"
            >
              <div className="text-[11px] font-medium text-slate-500 dark:text-slate-400 truncate">
                {item.label}
              </div>
              <div className="text-lg font-extrabold text-slate-900 dark:text-white tabular-nums mt-0.5">
                {item.count}
              </div>
            </div>
          ))}
        </div>
      </div>

      {/* Data yang Tetap Aman */}
      <div className="rounded-2xl border border-emerald-200 dark:border-emerald-900/60 bg-emerald-50/60 dark:bg-emerald-950/20 p-4 sm:p-5 flex items-start gap-3">
        <ShieldCheck className="w-5 h-5 text-emerald-600 dark:text-emerald-400 shrink-0 mt-0.5" />
        <div className="space-y-1.5 text-xs sm:text-sm text-emerald-900 dark:text-emerald-100">
          <div className="font-bold">Data yang tetap aman & tidak ikut terhapus:</div>
          <ul className="space-y-1 text-emerald-800/90 dark:text-emerald-200/90">
            <li className="flex items-center gap-1.5">
              <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
              Akun login, profil guru, dan peran (role) Anda
            </li>
            <li className="flex items-center gap-1.5">
              <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
              Data master kelas & siswa sekolah dari Admin
            </li>
            <li className="flex items-center gap-1.5">
              <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
              Kalender pendidikan & jadwal pelajaran resmi sekolah
            </li>
            <li className="flex items-center gap-1.5">
              <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
              Pengaturan global aplikasi, catatan BK, dan data milik guru lain
            </li>
          </ul>
        </div>
      </div>

      {/* Panel Konfirmasi */}
      <div className="bg-white dark:bg-slate-900 border border-rose-200 dark:border-rose-900/60 rounded-2xl p-5 space-y-4">
        <div className="flex items-start gap-2.5 text-xs sm:text-sm text-rose-700 dark:text-rose-300">
          <AlertTriangle className="w-4 h-4 shrink-0 mt-0.5" />
          <p>
            <strong>Tindakan permanen:</strong> Setelah direset, data yang terhapus tidak dapat
            dikembalikan kecuali Anda memiliki file cadangan (backup). Ketik{' '}
            <code className="px-1.5 py-0.5 rounded bg-rose-100 dark:bg-rose-950 font-mono font-bold">
              RESET
            </code>{' '}
            di bawah untuk mengonfirmasi.
          </p>
        </div>

        {offlineBlocked && (
          <div className="rounded-xl border border-amber-300 dark:border-amber-800 bg-amber-50 dark:bg-amber-950/40 px-3.5 py-2.5 text-xs font-medium text-amber-800 dark:text-amber-200">
            Koneksi internet sedang offline. Hubungkan ke internet terlebih dahulu agar data di Cloud
            Firestore dapat dihapus seluruhnya.
          </div>
        )}

        <div className="flex flex-col sm:flex-row gap-3">
          <input
            type="text"
            value={confirmText}
            onChange={(e) => setConfirmText(e.target.value)}
            disabled={resetting || offlineBlocked}
            placeholder="Ketik RESET untuk konfirmasi"
            className="flex-1 px-3.5 py-2.5 rounded-xl border border-slate-300 dark:border-slate-700 bg-white dark:bg-slate-800 text-sm font-mono uppercase tracking-wider focus:outline-none focus:ring-2 focus:ring-rose-500 disabled:opacity-60"
          />
          <button
            type="button"
            onClick={handleSubmit}
            disabled={!canConfirm || resetting || offlineBlocked}
            className="inline-flex items-center justify-center gap-2 px-5 py-2.5 rounded-xl bg-rose-600 hover:bg-rose-700 disabled:opacity-50 disabled:cursor-not-allowed text-white text-sm font-bold shadow-sm transition-colors cursor-pointer shrink-0"
          >
            {resetting ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" />
                Mereset Data...
              </>
            ) : (
              <>
                <RotateCcw className="w-4 h-4" />
                Reset Semua Data Saya
              </>
            )}
          </button>
        </div>

        {progressText && (
          <p className="text-xs font-medium text-slate-600 dark:text-slate-400">{progressText}</p>
        )}
      </div>
    </div>
  );
}
