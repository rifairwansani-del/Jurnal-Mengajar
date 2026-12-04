import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Loader2 } from 'lucide-react';
import { AccountsView } from './components/AccountsView';
import { DashboardView } from './components/DashboardView';
import { ConfirmDialogState, ConfirmModal, ToastContainer, ToastItem } from './components/FeedbackUI';
import { GradesView } from './components/GradesView';
import { JournalView } from './components/JournalView';
import { Layout } from './components/Layout';
import { LoginView } from './components/LoginView';
import { PeriodTransferModal } from './components/PeriodTransferModal';
import { ReportsView } from './components/ReportsView';
import { ScheduleView } from './components/ScheduleView';
import { SelfProfileModal } from './components/SelfProfileModal';
import { SettingsView } from './components/SettingsView';
import { StudentsView } from './components/StudentsView';
import { TeachersView } from './components/TeachersView';
import { usePortalStore } from './store/usePortalStore';
import { JournalEntry, MenuId, SemesterType, Teacher, TeachingSchedule } from './types';
import {
  collectAllAcademicYears,
  getPeriodScopedDatabase,
  getStudentsForClass,
  getTodayISO,
} from './utils/portalHelpers';
import { resolveUserRoleScope } from './utils/rolePermissions';

export default function App() {
  const {
    db,
    authLoading,
    signingIn,
    dataLoading,
    accessDeniedMessage,
    pendingUserEmail,
    fatalError,
    serverHasCredentials,
    syncing,
    lastSyncedAt,
    loginWithGoogle,
    loginWithCredentials,
    logout,
    upsertJournal,
    importJournalsBatch,
    deleteJournals,
    batchUpdateJournals,
    upsertSchedule,
    importSchedulesBatch,
    deleteSchedule,
    deleteSchedules,
    upsertGradesBatch,
    deleteGradesForStudents,
    upsertStudent,
    importStudentsBatch,
    deleteStudent,
    deleteStudentsBatch,
    upsertTeacher,
    batchUpdateTeachers,
    importTeachersBatch,
    deleteTeacher,
    deleteTeachersBatch,
    syncTeachersFromAccounts,
    upsertAccount,
    importAccountsBatch,
    deleteAccount,
    deleteAccountsBatch,
    updateSettings,
    setActivePeriod,
    pullDataBetweenPeriods,
    clearPeriodData,
    restoreDatabase,
    resetAllData,
    syncDatabaseNow,
  } = usePortalStore();

  if (fatalError) {
    throw fatalError;
  }

  useEffect(() => {
    document.title = db.settings.identity?.webTitle || 'Portal E-Guru v10.2';
  }, [db.settings.identity?.webTitle]);

  const [activeMenu, setActiveMenu] = useState<MenuId>('dashboard');
  const [selfProfileOpen, setSelfProfileOpen] = useState(false);
  const [headerTransferTarget, setHeaderTransferTarget] = useState<{
    academicYear: string;
    semester: SemesterType;
  } | null>(null);
  const [draftJournal, setDraftJournal] = useState<{
    mode: 'edit' | 'duplicate';
    entry: JournalEntry;
  } | null>(null);
  const [draftTeacherPrint, setDraftTeacherPrint] = useState<{
    teacherId: string;
    nonce: number;
  } | null>(null);

  const [toasts, setToasts] = useState<ToastItem[]>([]);
  const [confirmState, setConfirmState] = useState<ConfirmDialogState | null>(null);

  const scopedDb = useMemo(() => getPeriodScopedDatabase(db), [db]);
  const roleScope = useMemo(() => resolveUserRoleScope(scopedDb), [scopedDb]);

  useEffect(() => {
    if (!roleScope.caps.allowedMenus.includes(activeMenu)) {
      setActiveMenu('dashboard');
    }
  }, [activeMenu, roleScope.caps.allowedMenus]);

  const effectiveMenu: MenuId = roleScope.caps.allowedMenus.includes(activeMenu)
    ? activeMenu
    : 'dashboard';

  const handleSelectMenu = useCallback(
    (menu: MenuId) => {
      if (!roleScope.caps.allowedMenus.includes(menu)) {
        return;
      }
      setActiveMenu(menu);
    },
    [roleScope.caps.allowedMenus]
  );

  const showToast = useCallback(
    (type: 'success' | 'error' | 'info', message: string) => {
      const id = `${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      setToasts((prev) => [...prev, { id, type, message }]);
      setTimeout(() => {
        setToasts((prev) => prev.filter((t) => t.id !== id));
      }, 3800);
    },
    []
  );

  const dismissToast = useCallback((id: string) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  }, []);

  const showConfirm = useCallback((cfg: Omit<ConfirmDialogState, 'open'>) => {
    setConfirmState({ ...cfg, open: true });
  }, []);

  const pendingLoginToastRef = useRef(false);

  useEffect(() => {
    if (pendingLoginToastRef.current && db.session.isLoggedIn && !dataLoading) {
      pendingLoginToastRef.current = false;
      const roleLabel = db.session.userRole ? ` (${db.session.userRole})` : '';
      showToast(
        'success',
        `Berhasil masuk sebagai ${db.session.userName || db.session.email}${roleLabel}.`
      );
    }
  }, [
    db.session.isLoggedIn,
    db.session.userName,
    db.session.email,
    db.session.userRole,
    dataLoading,
    showToast,
  ]);

  useEffect(() => {
    if (pendingLoginToastRef.current && accessDeniedMessage) {
      pendingLoginToastRef.current = false;
      showToast('error', accessDeniedMessage);
    }
  }, [accessDeniedMessage, showToast]);

  const handleEditJournalFromDashboard = useCallback(
    (entry: JournalEntry) => {
      if (!roleScope.caps.canWriteJournals || !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
        showToast('error', 'Peran Anda hanya memiliki akses baca atau di luar lingkup kelas ini.');
        return;
      }
      setDraftJournal({ mode: 'edit', entry });
      setActiveMenu('journal');
      showToast('info', `Mode edit dibuka untuk jurnal ${entry.className} (${entry.subject}).`);
    },
    [roleScope, showToast]
  );

  const handleDuplicateJournalFromDashboard = useCallback(
    (entry: JournalEntry) => {
      if (!roleScope.caps.canWriteJournals || !roleScope.canWriteJournalFor(entry.className, entry.subject)) {
        showToast('error', 'Peran Anda hanya memiliki akses baca atau di luar lingkup kelas ini.');
        return;
      }
      setDraftJournal({ mode: 'duplicate', entry });
      setActiveMenu('journal');
      showToast('info', `Salinan jurnal ${entry.className} (${entry.subject}) disiapkan.`);
    },
    [roleScope, showToast]
  );

  const handleCreateJournalFromSchedule = useCallback(
    (item: TeachingSchedule) => {
      if (!roleScope.caps.canWriteJournals || !roleScope.canWriteJournalFor(item.className, item.subject)) {
        showToast('error', 'Anda tidak memiliki izin mengisi jurnal untuk jadwal ini.');
        return;
      }
      const attendance: JournalEntry['attendance'] = {};
      getStudentsForClass(
        scopedDb.students,
        item.className,
        scopedDb.settings.specialClassMemberships
      ).forEach((s) => {
        attendance[s.id] = { status: 'H', note: '' };
      });

      const entry: JournalEntry = {
        id: `draft-${Date.now()}`,
        date: getTodayISO(),
        jamKe: item.jamKe,
        className: item.className,
        subject: item.subject,
        topic: '',
        activity: '',
        academicYear: db.session.academicYear,
        semester: db.session.semester,
        attendance,
        createdAt: new Date().toISOString(),
      };
      setDraftJournal({ mode: 'duplicate', entry });
      setActiveMenu('journal');
      showToast('info', `Form jurnal disiapkan untuk ${item.className} (${item.subject}).`);
    },
    [
      roleScope,
      scopedDb.students,
      scopedDb.settings.specialClassMemberships,
      db.session.academicYear,
      db.session.semester,
      showToast,
    ]
  );

  const clearDraftJournal = useCallback(() => {
    setDraftJournal(null);
  }, []);

  const handleOpenPrintForTeacher = useCallback(
    (teacher: Teacher) => {
      if (!roleScope.caps.allowedMenus.includes('reports')) return;
      setDraftTeacherPrint({ teacherId: teacher.id, nonce: Date.now() });
      setActiveMenu('reports');
      showToast('info', `Pusat Laporan dibuka & disiapkan untuk ${teacher.name}.`);
    },
    [roleScope.caps.allowedMenus, showToast]
  );

  const clearDraftTeacherPrint = useCallback(() => {
    setDraftTeacherPrint(null);
  }, []);

  const handleSyncNow = useCallback(async () => {
    const res = await syncDatabaseNow();
    showToast(res.ok ? 'success' : 'error', res.message);
  }, [syncDatabaseNow, showToast]);

  const availableAcademicYears = useMemo(() => collectAllAcademicYears(db), [db]);

  return (
    <>
      {!db.session.isLoggedIn ? (
        <LoginView
          settings={db.settings}
          authLoading={authLoading || dataLoading}
          signingIn={signingIn}
          accessDeniedMessage={accessDeniedMessage}
          pendingUserEmail={pendingUserEmail}
          serverHasCredentials={serverHasCredentials}
          onGoogleLogin={async (academicYear, semester, applyPeriodOverride) => {
            pendingLoginToastRef.current = true;
            await loginWithGoogle(academicYear, semester, applyPeriodOverride);
            setActiveMenu('dashboard');
          }}
          onCredentialsLogin={async (username, password, academicYear, semester, applyPeriodOverride) => {
            pendingLoginToastRef.current = true;
            await loginWithCredentials(username, password, academicYear, semester, applyPeriodOverride);
            setActiveMenu('dashboard');
          }}
          onSwitchAccount={async () => {
            await logout();
            showToast('info', 'Silakan pilih akun Google lain.');
          }}
        />
      ) : dataLoading ? (
        <div className="min-h-screen bg-slate-50 flex flex-col items-center justify-center gap-3 text-slate-600">
          <Loader2 className="w-7 h-7 animate-spin text-indigo-600" />
          <p className="text-sm font-medium">Menyinkronkan data dari Cloud Firestore...</p>
        </div>
      ) : (
        <Layout
          activeMenu={effectiveMenu}
          onSelectMenu={handleSelectMenu}
          settings={db.settings}
          session={db.session}
          db={db}
          availableAcademicYears={availableAcademicYears}
          onChangePeriod={(academicYear, semester) => {
            setActivePeriod(academicYear, semester);
            showToast(
              'success',
              roleScope.caps.canSwitchGlobalPeriod
                ? `Periode aktif sekolah diubah ke TA ${academicYear} (${semester}).`
                : `Tampilan periode sesi dibuka ke TA ${academicYear} (${semester}).`
            );
          }}
          onCreateYearAndPull={
            roleScope.caps.canSwitchGlobalPeriod
              ? (academicYear, semester) => {
                  setActivePeriod(academicYear, semester);
                  setHeaderTransferTarget({ academicYear, semester });
                }
              : undefined
          }
          onOpenPeriodTransfer={
            roleScope.caps.canSwitchGlobalPeriod
              ? () =>
                  setHeaderTransferTarget({
                    academicYear: db.session.academicYear,
                    semester: db.session.semester,
                  })
              : undefined
          }
          onOpenSelfProfile={
            roleScope.matchedAccount && !roleScope.caps.isAdmin
              ? () => setSelfProfileOpen(true)
              : undefined
          }
          syncing={syncing}
          lastSyncedAt={lastSyncedAt}
          onSyncNow={() => {
            void handleSyncNow();
          }}
          onLogout={() => {
            void logout().then(() => {
              showToast('info', 'Anda telah keluar dari sesi Portal E-Guru.');
            });
          }}
        >
          {effectiveMenu === 'dashboard' && (
            <DashboardView
              db={db}
              onNavigate={handleSelectMenu}
              onChangePeriod={(academicYear, semester) => {
                setActivePeriod(academicYear, semester);
                showToast(
                  'success',
                  roleScope.caps.canSwitchGlobalPeriod
                    ? `Periode aktif dibuka: TA ${academicYear} (${semester}).`
                    : `Tampilan periode sesi dibuka: TA ${academicYear} (${semester}).`
                );
              }}
              onStartJournalFromSchedule={handleCreateJournalFromSchedule}
              onEditJournal={handleEditJournalFromDashboard}
              onDuplicateJournal={handleDuplicateJournalFromDashboard}
              onDeleteJournals={deleteJournals}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}

          {effectiveMenu === 'journal' && (
            <JournalView
              db={scopedDb}
              draftJournal={draftJournal}
              onClearDraft={clearDraftJournal}
              onUpsertJournal={upsertJournal}
              onImportJournalsBatch={importJournalsBatch}
              onDeleteJournals={deleteJournals}
              onBatchUpdateJournals={batchUpdateJournals}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}

          {effectiveMenu === 'schedule' && (
            <ScheduleView
              db={scopedDb}
              onUpsertSchedule={upsertSchedule}
              onImportSchedulesBatch={importSchedulesBatch}
              onDeleteSchedule={deleteSchedule}
              onDeleteSchedules={deleteSchedules}
              onCreateJournalFromSchedule={handleCreateJournalFromSchedule}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}

          {effectiveMenu === 'grades' && (
            <GradesView
              db={scopedDb}
              onUpsertGradesBatch={upsertGradesBatch}
              onDeleteGradesForStudents={deleteGradesForStudents}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}

          {effectiveMenu === 'students' && (
            <StudentsView
              db={scopedDb}
              onUpsertStudent={upsertStudent}
              onImportStudentsBatch={importStudentsBatch}
              onDeleteStudent={deleteStudent}
              onDeleteStudentsBatch={deleteStudentsBatch}
              onUpdateSettings={updateSettings}
              onBatchUpdateTeachers={batchUpdateTeachers}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}

          {effectiveMenu === 'teachers' && (
            <TeachersView
              db={scopedDb}
              onUpsertTeacher={upsertTeacher}
              onImportTeachersBatch={importTeachersBatch}
              onDeleteTeacher={deleteTeacher}
              onDeleteTeachersBatch={deleteTeachersBatch}
              onSyncFromAccounts={syncTeachersFromAccounts}
              onUpdateSettings={updateSettings}
              onOpenPrintForTeacher={handleOpenPrintForTeacher}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}

          {effectiveMenu === 'reports' && (
            <ReportsView
              db={db}
              draftTeacherPrint={draftTeacherPrint}
              onClearDraftTeacherPrint={clearDraftTeacherPrint}
              onUpdateSettings={updateSettings}
              onToast={showToast}
            />
          )}

          {effectiveMenu === 'accounts' && (
            <AccountsView
              db={db}
              onUpsertAccount={upsertAccount}
              onImportAccountsBatch={importAccountsBatch}
              onDeleteAccount={deleteAccount}
              onDeleteAccountsBatch={deleteAccountsBatch}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}

          {effectiveMenu === 'settings' && (
            <SettingsView
              db={db}
              onUpdateSettings={updateSettings}
              onBatchUpdateTeachers={batchUpdateTeachers}
              onChangePeriod={(academicYear, semester) => {
                setActivePeriod(academicYear, semester);
                showToast('success', `Periode aktif dibuka: TA ${academicYear} (${semester}).`);
              }}
              onPullDataBetweenPeriods={pullDataBetweenPeriods}
              onClearPeriodData={clearPeriodData}
              onRestoreDatabase={restoreDatabase}
              onResetAllData={resetAllData}
              syncing={syncing}
              lastSyncedAt={lastSyncedAt}
              onSyncNow={() => {
                void handleSyncNow();
              }}
              onToast={showToast}
              onConfirm={showConfirm}
            />
          )}
        </Layout>
      )}

      <PeriodTransferModal
        open={Boolean(headerTransferTarget)}
        db={db}
        initialTargetPeriod={headerTransferTarget}
        onClose={() => setHeaderTransferTarget(null)}
        onPullData={pullDataBetweenPeriods}
        onToast={showToast}
      />

      <SelfProfileModal
        open={selfProfileOpen}
        account={roleScope.matchedAccount}
        session={db.session}
        onClose={() => setSelfProfileOpen(false)}
        onSaveAccount={upsertAccount}
        onToast={showToast}
      />
      <ToastContainer toasts={toasts} onDismiss={dismissToast} />
      <ConfirmModal state={confirmState} onClose={() => setConfirmState(null)} />
    </>
  );
}
