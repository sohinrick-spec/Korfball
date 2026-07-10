# 合球隊管理系統 — Korfball Team Management System

A production-ready web app for managing a Hong Kong secondary school Korfball
team across multiple academic years. Frontend is a single static HTML file;
backend is Google Apps Script + Google Sheets.

---

## 1. Folder structure

```
korfball-system/
├── index.html        Frontend — single-page app (host anywhere: GitHub
│                      Pages, school server, or open the file directly)
├── Code.gs            Backend — the JSON API (paste into Apps Script)
├── SheetSetup.gs       One-time initializer — builds the spreadsheet schema
└── README.md           This file
```

---

## 2. Deployment instructions

### Step 1 — Create the spreadsheet & script project
1. Go to [sheets.google.com](https://sheets.google.com) → create a new
   blank spreadsheet. Name it e.g. **"Korfball Team Database"**.
2. In the sheet, open **Extensions → Apps Script**.
3. Delete the default `Code.gs` content and paste in the contents of this
   project's `Code.gs`.
4. Click **+** next to "Files" → **Script** → name it `SheetSetup` → paste
   in the contents of `SheetSetup.gs`.

### Step 2 — Initialize the schema
1. In the Apps Script editor, select the `SheetSetup.gs` file, choose the
   function `initializeSpreadsheet` in the function dropdown (top toolbar),
   and click **Run**.
2. The first run will ask for authorization — approve it (it's your own
   script acting on your own spreadsheet).
3. You should see a confirmation dialog and 6 new sheets: `Registration`,
   `FinalPlayers`, `Tournament`, `TournamentRegistrations`, `Admin`,
   `Attendance`, `Settings`.
4. A default admin account is seeded: **username `admin`, password
   `korfball2026`**. Log in once the app is deployed and change this
   (edit the `Admin` sheet directly, or ask a developer to add a
   "change password" admin action — the hash function is
   `hashPassword_(password, salt)` in `Code.gs`).

### Step 3 — Deploy as a Web App
1. In the Apps Script editor: **Deploy → New deployment**.
2. Click the gear icon → select type **Web app**.
3. Settings:
   - **Execute as:** Me (your account)
   - **Who has access:** Anyone
4. Click **Deploy**, authorize again if prompted.
5. Copy the **Web app URL** (ends in `/exec`).

### Step 4 — Connect the frontend
1. Open `index.html` in a text editor.
2. Find this line near the top of the `<script>` block:
   ```js
   const API_URL = 'https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec';
   ```
3. Replace the URL with the Web app URL you copied in Step 3.
4. Host `index.html` anywhere static files can be served:
   - **GitHub Pages** (recommended — free, HTTPS, matches your existing
     "軒軒陪你溫Bio" deployment pattern)
   - A school web server
   - Even opening the file directly in a browser works for testing,
     though some browsers restrict `fetch` from `file://` origins — GitHub
     Pages or any real HTTP server is safer.

### Step 5 — Redeploying after code changes
Every time you edit `Code.gs`, you must create a **new deployment version**
(Deploy → Manage deployments → pencil icon → New version) or the live Web
App URL will keep serving the old code. The URL itself stays the same
across versions, so `index.html` never needs to change after Step 4.

---

## 3. Google Sheets schema

### Sheet 1 — `Registration`
| Column | Type | Notes |
|---|---|---|
| Timestamp | datetime | Set on submit, HK time |
| StudentID | text | Unique per student |
| StudentName | text | |
| Class | text | e.g. `5A` |
| DOB | date | |
| Preference1–5 | number | Jersey number preferences, in priority order |
| JerseySize | text | Dropdown value incl. height range, e.g. `M (165-172cm)` |
| EmergencyContact | text | Name |
| Phone | text | Emergency phone |
| AcademicYear | text | e.g. `2025-2026` |
| Status | text | `Pending` or `Allocated` |

### Sheet 2 — `FinalPlayers`
| Column | Type | Notes |
|---|---|---|
| StudentID | text | |
| StudentName | text | |
| Class | text | |
| DOB | date | |
| AssignedJerseyNumber | number | Set by jersey allocation |
| JerseySize | text | |
| JoinDate | date | Used for attendance N/A logic |
| LeaveDate | date | Optional; blank = still active |
| ParentConsent | text | `Yes` / `No` |
| StudentCardCopy | text | URL/link, admin-editable |
| HKIDCopy | text | URL/link, admin-editable |
| AttendancePercent | number | Computed on read, not stored |
| AcademicYear | text | Year the player joined |

### Sheet 3 — `Tournament`
| Column | Type | Notes |
|---|---|---|
| TournamentID | text | Auto-generated, e.g. `T1730000000000` |
| TournamentName | text | |
| Location | text | |
| CompetitionDate | date | |
| Deadline | date | Registration deadline (HK time) |
| Description | text | |
| MaxPlayers | number | |
| Status | text | `Open` / `Closed` |
| AcademicYear | text | |

### Sheet 4 — `TournamentRegistrations`
| Column | Type | Notes |
|---|---|---|
| TournamentID | text | FK → Tournament |
| StudentID | text | FK → FinalPlayers |
| StudentName | text | |
| Class | text | |
| ParentConsent | text | `Yes` / `No` |
| Timestamp | datetime | |
| Status | text | `Registered` / `Cancelled` |

### Sheet 5 — `Admin`
| Column | Type | Notes |
|---|---|---|
| Username | text | |
| PasswordHash | text | SHA-256(salt + '::' + password) |
| Salt | text | Random UUID per account |

*Passwords are never stored in plaintext.*

### Sheet 6 — `Attendance`
| Column | Type | Notes |
|---|---|---|
| AttendanceDate | date | |
| StudentID | text | FK → FinalPlayers |
| Status | text | `Present` / `Absent` / `Leave` |
| Timestamp | datetime | Last-updated time |

*Note: `N/A` (outside a player's Join/Leave window) is never written to
this sheet — it's computed automatically at read time by comparing the
attendance date to each player's `JoinDate`/`LeaveDate`, per the
business rule that training dates outside a player's active window don't
count as absences.*

### Sheet 7 — `Settings`
| Column | Type | Notes |
|---|---|---|
| Key | text | e.g. `CurrentAcademicYear` |
| Value | text | e.g. `2025-2026` |

---

## 4. API documentation

All requests: `POST {API_URL}` with `Content-Type: text/plain` and a JSON
string body (text/plain avoids Apps Script's lack of CORS pre-flight
support). Every response is JSON with at least `{ ok: boolean }`; on
failure, `{ ok: false, error: string }`.

Admin actions additionally require `"token"` in the body, obtained from
`adminLogin`. Tokens expire after 4 hours of Apps Script `CacheService`
TTL.

### Public actions

| Action | Payload | Returns |
|---|---|---|
| `registerTeam` | `{ data: { studentId, studentName, className, dob, pref1..pref5, jerseySize, emergencyName, emergencyPhone } }` | `{ ok, card }` or `{ ok:false, duplicate:true, error }` |
| `checkTeamRegistrationStatus` | `{ studentId }` | `{ ok, registered }` |
| `getOpenTournaments` | `{}` | `{ ok, tournaments: [...] }` |
| `registerTournament` | `{ data: { tournamentId, studentId, studentName, className, consent } }` | `{ ok }` / `{ ok:false, notInTeam:true }` / `{ ok:false, alreadyRegistered:true }` |
| `checkTournamentRegistration` | `{ tournamentId, studentId }` | `{ ok, registered }` |
| `cancelTournamentRegistration` | `{ tournamentId, studentId }` | `{ ok }` |
| `adminLogin` | `{ username, password }` | `{ ok, token, username }` |

### Admin actions (require `token`)

| Action | Payload | Returns |
|---|---|---|
| `getDashboardStats` | `{}` | `{ ok, stats: { todayAttendanceRate, top3, lowAttendance, activeTournaments, registeredPlayers, pendingConsent } }` |
| `getRegistrations` | `{}` | `{ ok, registrations: [...] }` (pending only) |
| `allocateJerseyNumbers` | `{ registrationIds: [studentId,...] \| null }` | `{ ok, results: [{studentId, assignedNumber}, ...] }` |
| `getFinalPlayers` | `{}` | `{ ok, players: [...] }` |
| `updateFinalPlayer` | `{ studentId, fields: {ColumnName: value} }` | `{ ok }` |
| `getTournamentsAdmin` | `{}` | `{ ok, tournaments: [...] }` (includes `registeredCount`) |
| `createTournament` | `{ data: {...} }` | `{ ok, tournamentId }` |
| `updateTournament` | `{ tournamentId, data: {...} }` | `{ ok }` |
| `deleteTournament` | `{ tournamentId }` | `{ ok }` |
| `getTournamentPlayers` | `{ tournamentId }` | `{ ok, players: [...] }` |
| `getAttendanceRoster` | `{ date? }` (defaults today) | `{ ok, date, roster: [...] }` |
| `saveAttendance` | `{ date, records: [{studentId, status}] }` | `{ ok }` |
| `getAttendanceDates` | `{}` | `{ ok, dates: [...] }` |
| `getAnnualStats` | `{}` | `{ ok, players, top3, lowAttendance }` |
| `getCurrentYear` | `{}` | `{ ok, year }` |
| `archiveAcademicYear` | `{ newYearLabel }` | `{ ok, backupPrefix, newYear }` |

---

## 5. Business rules implemented

- **Duplicate team registration** blocked by `StudentID` lookup before insert.
- **Tournament registration** requires the student to already exist in
  `FinalPlayers` (i.e. have gone through team registration + jersey
  allocation). Blocked after the deadline (compared in `Asia/Hong_Kong`).
  Duplicate registration and post-deadline cancellation are both blocked.
- **Jersey allocation**: processes students by grade (S6 > S5 > S4...) so
  higher grades win preference conflicts; each student gets the first
  available number from their own 5 preferences; if all 5 are taken, the
  smallest unused number is assigned. See the full algorithm write-up as a
  comment above `handleAllocateJerseyNumbers` in `Code.gs`.
- **Attendance N/A logic**: a training date before a player's `JoinDate`,
  or after their `LeaveDate`, is automatically excluded from their
  attendance percentage — it is never written as "Absent", and it's
  excluded from the denominator, not just hidden.
- **Concurrency**: every write-handling request acquires a `LockService`
  script lock, preventing race conditions from concurrent submissions
  (e.g. two students registering at the same instant).
- **Server-side validation only**: the frontend's own checks are for UX
  only — every rule above is re-enforced in `Code.gs`, since the frontend
  can't be trusted.

---

## 6. Academic year rollover & class promotion

- **Archive Academic Year** (Admin → 學年管理) copies `Registration`,
  `Tournament`, `TournamentRegistrations`, and `Attendance` into
  `<OldYear>_Backup_<SheetName>` tabs, then clears the working sheets.
  `FinalPlayers` is backed up too, but **not** cleared — your roster
  carries over year to year, matching how a real team keeps its players.
- **Class promotion** (e.g. `5A → 6A`): this system intentionally supports
  both approaches mentioned in the brief:
  1. **Re-registration**: do nothing — returning students simply won't be
     in `Registration` for the new year, so leave `FinalPlayers.Class` as
     free-text and have the admin bulk-edit the `Class` column directly in
     Google Sheets each September (fastest for small rosters).
  2. **Bulk import**: since `FinalPlayers` is a normal Sheets tab, an
     admin can paste a new class-list column via Sheets' own tools, or a
     developer can add a `bulkUpdateClasses` admin action following the
     same `withAuth(...)` pattern as the other admin handlers.

---

## 7. Known scope notes

- `StudentCardCopy` / `HKIDCopy` in `FinalPlayers` are plain text/URL
  fields editable by admins directly in the sheet (or via
  `updateFinalPlayer`). The brief's registration/tournament forms don't
  call for a file-upload UI, so one wasn't built; if you want in-app file
  uploads later, they'd go through Drive's `Blob`/`DriveApp` APIs from a
  new admin action.
- Admin password change isn't wired to a UI button (to avoid a second,
  unguarded write path) — change it by editing the `Admin` sheet with a
  freshly computed hash (see `hashPassword_` in `Code.gs`), or add a
  `changePassword` admin action following the existing pattern.
