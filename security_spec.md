# Security Specification — Portal E-Guru v10.2

## 1. Authentication & Authorization Model
- **Authentication**: Firebase Authentication (Google Sign-In) with mandatory `email_verified == true`. No plaintext passwords are stored in client-readable Firestore collections.
- **Bootstrap Admin**: `rifairwansani@sma1kudus.sch.id` (always recognized as `Admin` and protected from deletion or demotion/deactivation).
- **Staff Authorization (`isStaff()`)**: Either `isBootstrapAdmin()` OR an active record in `/accounts/{emailLower}` (`status == 'Aktif'`).
- **Admin Authorization (`isAdmin()`)**: Either `isBootstrapAdmin()` OR an active record in `/accounts/{emailLower}` with `role == 'Admin'`.
- **Unregistered / Inactive Users**: Signed-in users who are neither Bootstrap Admin nor listed as `Aktif` in `/accounts` can only create/read their own `/users/{uid}` document (with `role == 'Pending'`) and check their own `/accounts/{authEmail}` document (`get` only). They cannot read or write any operational data.

## 2. Collection Access Matrix
| Collection | Get | List | Create | Update | Delete |
| --- | --- | --- | --- | --- | --- |
| `/users/{userId}` | Owner or Admin | Admin | Owner (`role == 'Pending'` or Bootstrap Admin `'Admin'`) | Admin, or Owner (`role` & `email` immutable, `affectedKeys` only `displayName`, `lastLoginAt`) | Admin |
| `/accounts/{accountId}` | Self (`authEmail() == accountId`) or Staff | Staff | Admin (`accountId == email.lower()`) | Admin, or Staff self (`lastLogin`, `name`, `nip`, `signatureImage`, and `schoolStampImage` for Kepsek only); Bootstrap Admin stays Admin+Aktif | Admin (cannot delete Bootstrap Admin) |
| `/credential_sync/{accountId}` | Admin | Admin | Admin (`accountId == email.lower()`) | Admin (`accountId` immutable) | Admin |
| `/students/{studentId}` | Staff | Staff | Admin | Admin, or Wali Kelas / Guru BK (`nis`, `nisn`, `className`, `homeroomTeacher`, `counselorTeacher`, `academicYear`, `semester` immutable) | Admin |
| `/teachers/{teacherId}` | Staff | Staff | Admin | Admin (`id` immutable) | Admin |
| `/schedules/{scheduleId}` | Staff | Staff | Admin or Guru Mapel | Admin or Guru Mapel (`id` immutable) | Admin or Guru Mapel |
| `/journals/{journalId}` | Staff | Staff | Admin, Guru Mapel, Wali Kelas, or Guru BK | Admin, Guru Mapel, Wali Kelas, or Guru BK (`id` & `createdAt` immutable) | Admin, Guru Mapel, Wali Kelas, or Guru BK |
| `/grades/{gradeId}` | Staff | Staff | Admin, Guru Mapel, or Wali Kelas | Admin, Guru Mapel, or Wali Kelas (`id` immutable) | Admin, Guru Mapel, or Wali Kelas |
| `/settings/global` | Staff | Staff (`global` only) | Admin | Admin | Admin |
| Catch-all `/{document=**}` | Deny | Deny | Deny | Deny | Deny |

## 3. Data Integrity & Anti-Abuse Constraints
- All IDs validated (`1..160` chars, no `/` and not `.` / `..`).
- String lengths bounded on every field (`<= 350,000` chars on image DataURLs to stay well below Firestore's 1MB document limit).
- Nested map and list sizes strictly bounded (`identity <= 30`, `signaturePosition <= 25`, `reportPrintPreferences <= 30`, `kopSurat <= 30`, `attendance <= 250`, `masterClasses/Subjects <= 100`).
- Numeric grade scores constrained to `null` or `0..100`.
- Strict `keys().hasAll(...)` and `keys().hasOnly(...)` field whitelisting on all entities.
- Server timestamps (`request.time`) enforced on `serverCreatedAt` (create-only, immutable on update) and `serverUpdatedAt` on writes.
