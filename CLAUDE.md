# CLAUDE.md

Guidance for Claude Code when working in this repository.

## What this is

**Urvar HR** — a local, single-user attendance / leave / salary tracker for **Urvar Natural
Private Limited** (organic bio-fertilizer company, West Bengal, India). Runs on the owner's Mac
and is used from an iPhone on the same Wi-Fi. No auth, no external database — all data lives in
one JSON file.

## Commands

```bash
npm install            # install deps (express, uuid, date-fns, exceljs)
node server.js         # start on http://localhost:3000 (prints LAN URL for phone)
lsof -ti tcp:3000 | xargs kill   # stop the server
```

There is no build step, no test suite, and no linter. The frontend is plain HTML/CSS/JS served
as a static file — editing `public/index.html` and refreshing the browser is the full loop
(hard-refresh ⌘⇧R to bust the cached favicon/logo).

## Architecture

Three things, deliberately kept simple:

- **[server.js](server.js)** — one ES-module Express file. Sections in order: reference data
  (leave types), seed data, data layer, helpers (salary/date/effective-status), then routes
  grouped by resource (attendance, employees, leaves, payments, reports, holidays, settings).
- **[public/index.html](public/index.html)** — the entire SPA (HTML + CSS + vanilla JS in one
  file). No framework, no bundler. A `navigate(page)` router swaps `renderX(main)` functions
  into `#main`. DOM is built with a small `el(tag, attrs, ...kids)` helper; inline handlers go
  through the `App` global. Key helpers: `api()/get/post/put/del` (with localStorage cache for
  offline reads), `toast()`, `modal()/confirmDialog()`, `effectiveStatus()`, `fuzzyMatch()`.
- **[data/urvar_attendance.json](data/)** — the whole database: `{ employees, attendance,
  leaves, payments, holidays, settings }`. Auto-created with seed data on first boot. The
  server loads it into memory once and rewrites the whole file on every mutation (`saveDB()`
  writes to `…json.tmp` then atomically `rename`s over the live file, so a crash mid-write
  can't corrupt it). **This file is the source of truth and the backup unit — never delete it
  casually.**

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

## Domain rules that are easy to get wrong

- **Weekly off is per-employee**, read from `employee.weeklyOff` (a weekday name or `null`).
  Poltu & Sanjoy = Sunday, **KaliCharan = Monday**, **Modon = null (no off day)**. Do NOT
  hard-code "Sunday" anywhere — use `isWeeklyOff(emp, date)`.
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
  topbar/favicon/home-screen) and `public/urvar-logo.png` (full lockup with the URVAR
  wordmark). Source: `../websites Photos/urvar logo copy.png`.

## Verifying changes

No automated tests. Verify by running the server and exercising the API / UI, e.g.:

```bash
curl -s localhost:3000/api/employees                      # 4 employees, correct weeklyOff/salary
curl -s "localhost:3000/api/reports/salary?month=2026-05" # deductions/net per employee
curl -s "localhost:3000/api/reports/export?month=2026-05" -o /tmp/x.xlsx && file /tmp/x.xlsx
```

Attendance persistence is the canonical smoke test: POST an attendance record, restart the
server, GET it back.
