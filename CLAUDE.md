# CLAUDE.md

Guidance for Claude Code when working in this repository.

## What this is

**Urvar HR** — a local, single-user attendance / leave / salary tracker for **Urvar Natural
Private Limited** (organic bio-fertilizer company, West Bengal, India). Used from an iPhone (or
any device) over the internet via `https://hr.urvarindia.com`. Shared-password auth; data lives
in a local PostgreSQL database (`urvar_hr`) — migrated from a single JSON file on 2026-08-27.

**Production moved from the owner's Mac to a Windows PC on 2026-08-31** (PM2 + Cloudflare
Tunnel — see "Windows / PM2 / Cloudflare Tunnel deployment" below). The Mac/`launchd` setup
described later in this section is **retired** — kept here only as history, since the incident
narratives below (the chmod lockout, the Postgres migration) happened on that Mac and are still
useful context for understanding *why* the app looks the way it does.

## Commands

```bash
npm install                        # install deps (express, pg, date-fns, exceljs, uuid)
psql -d urvar_hr -f db/schema.sql  # create tables (first time only)
node server.js                     # start on http://localhost:3000 (prints LAN URL for phone)
```

Connects via `DATABASE_URL` env var, default `postgresql://localhost:5432/urvar_hr`; the live
instance uses a dedicated `urvar_hr_app` role rather than the Postgres superuser (see deployment
section below). There is no build step, no test suite, and no linter. The frontend is plain
HTML/CSS/JS served as a static file — editing `public/index.html` and refreshing the browser is
the full loop (hard-refresh to bust the cached favicon/logo).

## Windows / PM2 / Cloudflare Tunnel deployment (current, since 2026-08-31)

Runs on a Windows PC, kept alive across reboots by two Windows Services — no terminal needs to
stay open, and neither needs anyone logged in:

- **PM2**, installed as a real Windows Service via
  [pm2-installer](https://github.com/jessety/pm2-installer) (runs as Local Service — plain
  `pm2-windows-startup`, which only fires at user login, was deliberately not used). Process
  config is `D:\urvar-hr\ecosystem.config.js` (**gitignored** — holds `APP_PASSWORD` and
  `DATABASE_URL` in plaintext). To pick up a `server.js` change on the running instance, from an
  **elevated** terminal: `pm2 restart urvar-attendance` (the PM2 equivalent of the Mac's
  `launchctl kickstart -k`) — `pm2` commands against this instance need elevation because the
  service runs as Local Service, not the interactive user.
- **cloudflared**, installed as a Windows Service (`cloudflared.exe service install`), publishing
  `https://hr.urvarindia.com` → `http://localhost:3000` with no inbound firewall ports opened
  (the tunnel is outbound-only). Binary lives at `C:\Cloudflared\bin\cloudflared.exe`. **Gotcha:**
  the service runs under the system profile, not the interactive user, so `cert.pem`, the
  `<tunnel-id>.json` credentials, and `config.yml` all had to be copied from
  `%USERPROFILE%\.cloudflared\` into `C:\Windows\System32\config\systemprofile\.cloudflared\` —
  the service silently won't find them at the user path otherwise.
- **Postgres 18** (Windows service `postgresql-x64-18`, auto-start) with a dedicated
  `urvar_hr_app` role owning the `urvar_hr` database (not the superuser). `pg_hba.conf` requires
  `scram-sha-256` even for localhost connections.
- Production data was carried over from the Mac via `pg_dump`/`pg_restore` (custom format,
  cross-version Postgres 16→18 restore, not a file copy).

## Retired: Mac / launchd deployment (until 2026-08-31)

**The live instance ran via a `launchd` LaunchAgent, not a plain `node server.js` in a terminal**
(`~/Library/LaunchAgents/com.urvar.hr-server.plist`, label `com.urvar.hr-server`,
`KeepAlive`+`RunAtLoad`). `APP_PASSWORD`/`DATABASE_URL` were set via `launchctl setenv` at the
user-session level (the plist's own `EnvironmentVariables` block was empty). Local Postgres was
[Postgres.app](https://postgresapp.com) (not Homebrew) — `pg_dump`/`psql` binaries lived at
`/Applications/Postgres.app/Contents/Versions/16/bin/`, not on the default shell `PATH`.
**Caution if ever resurrected:** `launchctl print gui/$(id -u)/com.urvar.hr-server` dumps the
service's live environment, `APP_PASSWORD` included, in plaintext.

There is no build step, no test suite, and no linter. The frontend is plain HTML/CSS/JS served
as a static file — editing `public/index.html` and refreshing the browser is the full loop
(hard-refresh ⌘⇧R to bust the cached favicon/logo).

## Architecture

Three things, deliberately kept simple:

- **[server.js](server.js)** — one ES-module Express file. Sections in order: reference data
  (leave types), database connection (`pg` pool + row mappers), helpers (salary/date/effective-
  status), then routes grouped by resource (attendance, employees, leaves, payments, reports,
  holidays, settings). No in-memory `db` object anymore — every route queries Postgres directly;
  report routes (`loadReportContext`) fetch the month's rows once, then run the same
  `effectiveStatus`/`computeSalary` JS logic as before the migration (deliberately kept in JS,
  not ported to SQL, to avoid behavior drift in the salary math — see "Domain rules" below).
- **[public/index.html](public/index.html)** — the entire SPA (HTML + CSS + vanilla JS in one
  file). No framework, no bundler. A `navigate(page)` router swaps `renderX(main)` functions
  into `#main`. DOM is built with a small `el(tag, attrs, ...kids)` helper; inline handlers go
  through the `App` global. Key helpers: `api()/get/post/put/del` (with localStorage cache for
  offline reads), `toast()`, `modal()/confirmDialog()`, `effectiveStatus()`, `fuzzyMatch()`.
  Unchanged by the Postgres migration — talks only to the `/api/*` REST layer. `:root` also
  carries a spacing/elevation/radius/motion token scale (`--sp-*`, `--shadow-sm/md/lg`,
  `--radius-sm/lg`, `--ease`/`--dur-*`) added alongside the original palette vars, plus the
  `--fs-*` type scale (`--fs-xs` through `--fs-display`), which as of the 2026-09-02 UI/UX polish
  pass is actually applied wherever a hand-rolled `font-size` exactly matches a token value —
  reuse these for any new spacing/shadow/timing/type value rather than hand-rolling a new
  pixel/duration. Colors that used to be embedded hex literals (the `.alert`/`.offline` banner
  brown, the leave-composition-chart yellow, the leave-type-fallback gray) are now `:root` vars
  too (`--alert-bg/-border/-text`, `--leave-yellow`, `--cell-empty`). The inline `<svg><symbol>`
  sprite (top of `<body>`) + `svgIco(name)` helper (next to `el()`) originally covered only a
  handful of plain-glyph icons (check/menu/close/chevrons/warning); the same pass extended it to
  **all 7 sidebar `NAV` icons** (bar-chart/check/users/calendar/credit-card/trending-up/sliders),
  removing what had been a special-cased emoji-vs-SVG split where only Attendance got an SVG icon
  — a deliberate exception to "everything else stays emoji," made because that split was visibly
  inconsistent; emoji elsewhere in the app (stat cards, alert badges, quick-action pills, etc.)
  are still emoji by design, don't convert those without a similar concrete reason. `modal()`
  centrally handles focus-on-open, Escape-to-close, and focus-restore for every dialog in the app
  (`_modalCleanup`) — don't add per-modal keyboard/focus handling.
- **PostgreSQL (`urvar_hr` database, schema in [db/schema.sql](db/schema.sql))** — the source of
  truth: `employees, attendance, leaves, payments, holidays, settings` tables. Employee ids stay
  `EMP00N` (generated from `employee_id_seq`, not a real `uuid`); everything else uses native
  `uuid` primary keys. `UNIQUE(employee_id, date)` on attendance and `UNIQUE(employee_id,
  work_month)` on payments are real DB constraints now (were app-level `find`-before-insert
  checks in the JSON era). Employee deletes are `ON DELETE RESTRICT` — deleting an employee with
  any attendance/leave/payment history now fails loudly (HTTP 409) instead of silently orphaning
  those rows, which is what happened to EMP003 (Sanjoy) pre-migration (see below).
- **[data/urvar_attendance.json](data/)** — retired. Historical snapshot of the pre-2026-08-27
  JSON-file database; no longer read or written by the app. Kept only as an archive.

All API responses are `{ success: true, data }` or `{ success: false, error }`. IDs are uuid v4
(except employees, which are `EMP00N`).

**Incident (2026-08-21 → 2026-08-27):** the whole repo (`data/`, `.git`, `node_modules`,
everything except `backups/`) got recursively chmod'd read-only in one shot — no owner-write
bit anywhere, so `saveDB()`'s `.tmp` write failed with `EACCES` on every mutation, and the
nightly `com.urvar.hr-backup` launchd job failed the same way (last backup Aug 21, none after).
Six days of attendance entered through the UI never reached disk — it looked saved
client-side (localStorage cache) but the server rejected every write. Root cause traced to a
manual/Finder-style recursive permission change on `~/Urvar`, not a bug in this app, likely
made to keep an unrelated multi-agent swarm (a separate Electron app, "Munder Difflin," running
autonomous coding agents against files under `~/Urvar`) from writing to the live JSON — it
overshot and locked the server's own write path too. **If the attendance page shows a gap with
no records, check `ls -ld data/ data/urvar_attendance.json` for missing `w` bits before assuming
it's a code bug** — `chmod -R u+w` (skip `backups/`, which should stay read-only) fixes it; no
server restart needed.

**Migration to Postgres (2026-08-27):** moved off the JSON file (see Architecture above) —
`saveDB()`'s single-file `.tmp`-then-`rename` write no longer exists, so this specific `EACCES`
failure mode can't recur for live writes. However, `backups/` is **still `dr-xr-xr-x` (read-only,
no owner-write bit) as of this migration** — the new `pg_dump`-based `scripts/backup-data.sh`
fails with the same permission error the old `cp`-based one would, meaning nightly backups have
likely been silently failing since the last JSON backup on **Aug 21** straight through to today,
independent of the Postgres migration. Not fixed here since `backups/` being read-only looked
deliberate (per the line above) rather than a leftover mistake — needs the owner's call on
whether/how to grant the nightly job write access before backups will run again.

**The lockout was much wider than this repo (2026-08-27):** turned out ~35 of ~38 folders under
`~/Urvar` (i.e. the whole tree, not just this app) were still `dr-xr-xr-x`/`dr-x------` from the
same incident — including folders belonging to *other* apps, e.g. `~/Urvar/Sales/`, which broke
a separate app ("pandora-erp") trying to save a PDF there with the identical `EACCES` error.
Fixed with a tree-wide `chmod -R u+w ~/Urvar`, excluding only `Attendance Tracker/backups/`
(the one directory confirmed deliberately read-only — no other `backups`-named directory exists
anywhere under `~/Urvar`). If another app under `~/Urvar` throws a similar `EACCES`/permission
error again, check `stat -f "%Sp" <dir>` before assuming it's that app's own bug.

**Mobile-first redesign + UX audit (2026-08-27 → 2026-08-28):** a visual-refresh pass over
`public/index.html` — new design tokens (see Architecture above), card/button/cardify/modal
polish, the mobile bottom-tab-bar active state switched from a full pill fill to a top accent
bar, two new breakpoints (`max-width:380px` small-phone tier, `min-width:1440px` wide-desktop
tier), the icon sprite, and the brand logo surfaced in the desktop sidebar footer + mobile More
sheet. Same pass fixed the Attendance page's worst friction point: the 6 status chips
(`.statusrow`) used to force a horizontal swipe before you could tap anything past "Full" —
they now wrap to 2 rows with Full/Absent weighted slightly heavier, no swipe needed. Separately,
a UX audit of all 7 pages produced 8 fixes worth calling out since they're now load-bearing
patterns: `modal()`'s focus/Escape handling (above), toast container `aria-live`, Record
Payment's stale-calculated-net warning (mirrors Edit Payment's existing check), overdue alerts
now carry a red "Overdue" / amber "Missing" badge (`kind:'balance'|'missing'` on the items
`computeOverdue()` returns), the employee-detail modal is tabbed (Leave/Payments/Attendance)
instead of one long scroll, and `annualLeaveMatrix()`/`reportGrid()` (too wide to `cardify`) get
a `wideTableWrap()` swipe-hint instead of silently scrolling. `server.js`'s `loginPage()` was
restyled to match; its logo is a **base64 data URI, not `<img src="urvar-logo.png">`** — the
auth-gate middleware (`app.use` above `express.static`) redirects everything except the literal
`/login` path to `/login`, so a real image request from the login page would itself get
redirected instead of loading. A companion "Urvar HR" design-system project exists on Claude
Design (design.claude.ai) with matching foundations/components/patterns cards — keep it in sync
when making further visual changes, and note a stray, unrelated `_ds/notion-design-system-*/`
folder sits inside that same project (a filing mistake from a different project, left alone).

**CSS cascade gotcha in `.sidebar` (found 2026-08-28):** the desktop sidebar-footer-logo change
above set `display:flex;flex-direction:column` on the **base** `.sidebar` rule (so the logo can
sit at the bottom via `margin-top:auto`). The mobile `@media (max-width:820px) .sidebar` override
sets `display:flex` again but never redeclared `flex-direction` — since a media-query override
only replaces properties it explicitly redeclares, the mobile tab bar silently inherited
`flex-direction:column` and rendered as a vertical stack instead of a horizontal row. Fixed by
adding an explicit `flex-direction:row` to the mobile override. **Lesson: any future edit to the
base (non-media-query) `.sidebar`/`.topbar`/`.main` rules must check whether the mobile override
needs to explicitly re-declare every property whose value differs at that breakpoint — nothing
resets automatically just because a later matching rule exists.**

**Security note (2026-08-27):** `launchctl print gui/<uid>/com.urvar.hr-server` was run while
diagnosing a restart and printed `APP_PASSWORD` in plaintext into the session transcript (see
Commands above for the redaction warning). No misuse occurred, but the password's value should
be treated as potentially exposed from that point forward — the owner's call on whether to
rotate `APP_PASSWORD` via `launchctl setenv`.

## Domain rules that are easy to get wrong

- **Weekly off is per-employee**, read from `employee.weeklyOff` (a weekday name or `null`). Do
  NOT hard-code "Sunday" anywhere — use `isWeeklyOff(emp, date)`. (As of the 2026-08-27 Postgres
  migration, live values are EMP001/Poltu = Monday, EMP002/KaliCharan = Sunday, EMP004 = null —
  **note this is swapped from what earlier versions of this file said** ("Poltu & Sanjoy =
  Sunday, KaliCharan = Monday"); the live data has drifted from that via real edits since. EMP004
  was seeded as "Modon" at ₹5000 but now reads name **"Night Guard"** (same as its `role` field)
  at ₹3000 — unclear if that's a deliberate rename or a data-entry slip; worth confirming with
  the owner rather than assuming either way. Sanjoy (EMP003) was deleted before this migration.)
- **Salary:** per-day = `basicSalary / 26` (fixed denominator). Deductions are computed per
  calendar day from each day's **effective status** (`unpaidWeight()` applied over
  `effectiveStatus`), so leave marked on the **Attendance page** and entries in the **Leave
  Tracker** both count — each calendar day once. Weights: **Absent → 1.0, LWP → 1.0, HD → 0.5,
  half_day status → 0.5, present with a single shift (Morning-only / Afternoon-only) → 0.5**;
  full-day present and all paid leave types → 0. (Salary always matches what the
  calendar/reports show.)
- **Join-date proration:** `computeSalary` walks the month day by day. Days **before
  `employee.joinDate` are skipped** — not counted as working days and not paid. Gross is then
  prorated `round(basicSalary × employedDays / monthDays)`, so a month entirely before joining
  computes to **0** and the partial first month is prorated (e.g. Modon joined 13-May-2026 →
  May = 19/31 of ₹5000). Whole months after joining are unchanged (`employedDays === monthDays`
  → gross === basic). The salary rows carry `employedDays` / `monthDays` / `prorated`, surfaced
  as a "Prorated · X/Y days" note in the calculator and report. `workingDays` is computed by a
  per-day filter (not subtraction), so a holiday landing on a weekly-off is not double-counted.
- **Salary cycle:** work in month X is expected to be paid by the **7th of month X+1**
  (`expectedPayday()`). This drives reminders/overdue alerts only — it is never enforced and
  the owner can record a payment on any date.
- **Payment records are snapshots of actual amounts paid**, not live values. The `netSalary`,
  `deductions`, etc. are frozen at record time and do NOT auto-recompute when attendance/leave
  later changes — by design, because some payments are deliberately off-calc (e.g. paid in full
  despite unpaid days). The salary calculator (`/api/reports/salary`) is only a prefill aid. A
  partial payment auto-sets `balance = net − paid` and `dueDate = paidDate + 3 days`.
  To re-sync a stale record, the **Edit payment** modal compares the stored net to the current
  calculated net for that work month and offers a one-click "Use calculated net"
  (`workMonthToISO()` maps `"May 2026"` → `2026-05`). Payments support full CRUD incl.
  `DELETE /api/payments/:id` (ledger 🗑 button) for removing mistaken entries — e.g. a record
  must NOT exist for the current/running month, since pay is only made after the 7th of the
  next month. **`POST /api/payments` rejects a duplicate** (same `employeeId` + `workMonth`)
  with HTTP 409 — edit the existing record instead; the calculator's "Record" button is
  disabled once a month is paid (and for not-yet-employed months).
- **Overdue alerts are two-tier** (Overview + Payments), computed live, never stored: (a)
  recorded partial balances past their `dueDate`, and (b) any non-zero-salary employee with no
  payment recorded for the last completed work month once today is past that month's 7th.
- **`effectiveStatus`** is implemented on BOTH server and client and must stay in sync.
  Precedence: stored attendance → covering leave entry → company holiday → weekly off →
  unmarked. Weekly-off and holiday days are computed, not stored. **Attendance Save / "Save
  all" only persist rows the user actually changed** (`draft.dirty`); untouched auto rows
  (weekly-off / holiday / leave-from-tracker) are never materialized into stored records — that
  would desync a stored `on_leave` from the Leave Tracker entry it duplicates.
- **Leave `days`** is a raw inclusive calendar-day count (weekly-offs are NOT excluded) and is
  user-editable (half-days use 0.5).

## Conventions

- Keep the no-dependency-creep posture: prefer date-fns + vanilla JS over adding libraries.
- Match the existing palette (CSS variables at the top of `index.html`) and the `el()` builder
  style rather than introducing new patterns.
- The brand logo is the real company artwork: `public/icon.png` (cropped leaf-square, used for
  topbar/favicon/home-screen) and `public/urvar-logo.png` (full portrait lockup with the URVAR
  wordmark, used as a low-opacity desktop sidebar-footer mark, a mobile More-sheet header mark,
  and — as a base64 data URI, see "Mobile-first redesign" above — on the login page). Source:
  `../websites Photos/urvar logo copy.png`.

## Verifying changes

No automated tests. Verify by running the server and exercising the API / UI, e.g.:

```bash
curl -s localhost:3000/api/employees                      # 3 employees, correct weeklyOff/salary
curl -s "localhost:3000/api/reports/salary?month=2026-05" # deductions/net per employee
curl -s "localhost:3000/api/reports/export?month=2026-05" -o /tmp/x.xlsx && file /tmp/x.xlsx
```

Attendance persistence is the canonical smoke test: POST an attendance record, restart the
server, GET it back (now proves Postgres durability rather than the JSON-file write path).

To compare directly against Postgres: `psql -d urvar_hr -c "select count(*) from employees"`
etc. — should match the API's counts.
