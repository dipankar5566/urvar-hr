// Urvar HR — Attendance, Leave & Salary tracker
// Single-file Express backend. Data persists to PostgreSQL (see db/schema.sql).
// Connect via DATABASE_URL env var, default postgresql://localhost:5432/urvar_hr.

import express from 'express';
import crypto from 'crypto';
import pg from 'pg';
import {
  format, parseISO, addDays, eachDayOfInterval,
  endOfMonth, getDaysInMonth, differenceInCalendarDays,
} from 'date-fns';
import ExcelJS from 'exceljs';
import path from 'path';
import os from 'os';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PORT = process.env.PORT || 3000;

const log = (...a) => console.log(`[${new Date().toISOString()}]`, ...a);
const err = (...a) => console.error(`[${new Date().toISOString()}]`, ...a);

// ── Reference data ────────────────────────────────────────────────────────
// annualQuota is the yearly allowance the client uses for balance display and low/exceeded
// alerts (see public/index.html annualLeaveMatrix/computeLeaveAlerts). null = uncapped —
// used for LWP/AL/HD, which aren't real entitlements. Defaults below are a starting policy,
// not a legal requirement; edit freely.
const LEAVE_TYPES = [
  { code: 'SL',  name: 'Sick Leave',        paid: 'yes',     color: '#FFC7CE', annualQuota: 12 },
  { code: 'ML',  name: 'Medical Leave',     paid: 'yes',     color: '#FFDAB9', annualQuota: 7 },
  { code: 'PL',  name: 'Personal Leave',    paid: 'yes',     color: '#E8DAEF', annualQuota: 7 },
  { code: 'LWP', name: 'Leave Without Pay', paid: 'no',      color: '#FFEB9C', annualQuota: null },
  { code: 'AL',  name: 'Adjusted Leave',    paid: 'yes',     color: '#D9E1F2', annualQuota: null },
  { code: 'PUJ', name: 'Puja Leave',        paid: 'yes',     color: '#D5F5E3', annualQuota: null },
  { code: 'BRV', name: 'Bereavement',       paid: 'yes',     color: '#F2F3F4', annualQuota: null },
  { code: 'HD',  name: 'Half Day',          paid: 'partial', color: '#FCE4D6', annualQuota: null },
];

// (Unpaid-day weighting lives with the salary helpers — see unpaidWeight below.)

// ── Database ───────────────────────────────────────────────────────────────
// Keep DATE columns as raw 'YYYY-MM-DD' strings rather than JS Date objects — the app
// compares/formats dates as strings throughout (join-date proration, month-prefix filters,
// leave-range checks), same as when they lived in the JSON file. oid 1082 = date.
pg.types.setTypeParser(1082, (val) => val);

const pool = new pg.Pool({
  connectionString: process.env.DATABASE_URL || 'postgresql://localhost:5432/urvar_hr',
});
pool.on('error', (e) => err('Idle Postgres client error:', e));

async function q(text, params) {
  const { rows } = await pool.query(text, params);
  return rows;
}

// Row mappers: snake_case DB columns → the app's existing camelCase field names, so
// everything downstream (routes, effectiveStatus, computeSalary) is unchanged from the
// JSON-file era.
const mapEmployee = (r) => ({
  id: r.id, name: r.name, role: r.role, weeklyOff: r.weekly_off,
  basicSalary: Number(r.basic_salary), phone: r.phone, joinDate: r.join_date,
  address: r.address, pan: r.pan, aadhaar: r.aadhaar,
  bankAccount: r.bank_account, bankIfsc: r.bank_ifsc,
});
const mapAttendance = (r) => ({
  id: r.id, employeeId: r.employee_id, date: r.date, status: r.status,
  shift: r.shift, leaveType: r.leave_type, notes: r.notes,
  markedAt: r.marked_at.toISOString(), markedBy: r.marked_by,
});
const mapLeave = (r) => ({
  id: r.id, employeeId: r.employee_id, startDate: r.start_date, endDate: r.end_date,
  leaveType: r.leave_type, days: Number(r.days), notes: r.notes, status: r.status,
  createdAt: r.created_at.toISOString(),
});
const mapPayment = (r) => ({
  id: r.id, employeeId: r.employee_id, workMonth: r.work_month, paidDate: r.paid_date,
  basicSalary: Number(r.basic_salary), leaveDays: Number(r.leave_days),
  deductions: Number(r.deductions), phoneRecharge: Number(r.phone_recharge),
  grossSalary: Number(r.gross_salary), netSalary: Number(r.net_salary),
  amountPaid: Number(r.amount_paid), balance: Number(r.balance),
  dueDate: r.due_date, paymentType: r.payment_type, notes: r.notes,
  createdAt: r.created_at.toISOString(),
});
const mapHoliday = (r) => ({ id: r.id, date: r.date, name: r.name });

// ── Helpers ────────────────────────────────────────────────────────────────
const ok   = (res, data) => res.json({ success: true, data });
const fail = (res, message, code = 400) => res.status(code).json({ success: false, error: message });

const weekdayName = (dateStr) => format(parseISO(dateStr), 'EEEE');
const isWeeklyOff = (emp, dateStr) => !!emp.weeklyOff && weekdayName(dateStr) === emp.weeklyOff;
const holidayOn = (holidays, dateStr) => holidays.find((h) => h.date === dateStr) || null;
const leaveCovering = (leaves, empId, dateStr) =>
  leaves.find((l) => l.employeeId === empId && l.startDate <= dateStr && dateStr <= l.endDate) || null;

// Index of stored attendance keyed by "employeeId|date". Built once per request (inside
// loadReportContext) and passed via ctx so effectiveStatus/computeSalary stay O(days)
// instead of re-scanning the attendance array for every employee × day.
function attIndex(attendance) {
  const idx = new Map();
  for (const a of attendance) idx.set(`${a.employeeId}|${a.date}`, a);
  return idx;
}

// Effective status for a day, factoring in stored marks, leaves, holidays and weekly off.
// ctx = { idx, leaves, holidays } — a request-scoped bundle of the rows relevant to one
// report's date range, fetched via SQL once per request (see loadReportContext) rather
// than read off a global in-memory db object as before.
function effectiveStatus(emp, dateStr, ctx) {
  const stored = ctx.idx.get(`${emp.id}|${dateStr}`);
  if (stored) return { ...stored, source: 'marked' };
  const lv = leaveCovering(ctx.leaves, emp.id, dateStr);
  if (lv) return { status: 'on_leave', shift: null, leaveType: lv.leaveType, source: 'leave' };
  const h = holidayOn(ctx.holidays, dateStr);
  if (h) return { status: 'holiday', shift: null, leaveType: null, name: h.name, source: 'holiday' };
  if (isWeeklyOff(emp, dateStr)) return { status: 'weekly_off', shift: null, leaveType: null, source: 'auto' };
  return { status: 'unmarked', shift: null, leaveType: null, source: 'none' };
}

// Unpaid-day weight for a day's EFFECTIVE status. Because effectiveStatus already merges
// attendance marks (priority) with Leave Tracker entries, this counts each calendar day once
// regardless of where the leave was recorded: absent → 1, LWP → 1, HD → 0.5, all else → 0.
function unpaidWeight(eff) {
  if (eff.status === 'absent') return 1;
  if (eff.status === 'half_day') return 0.5;
  // A single worked shift (Morning-only / Afternoon-only) is half a day's pay.
  if (eff.status === 'present') return eff.shift && eff.shift !== 'full' ? 0.5 : 0;
  if (eff.status === 'on_leave') return eff.leaveType === 'HD' ? 0.5 : eff.leaveType === 'LWP' ? 1 : 0;
  return 0;
}

function computeSalary(emp, monthStr, phoneRecharge = 0, ctx) {
  const monthStart = parseISO(`${monthStr}-01`);
  const totalDays = getDaysInMonth(monthStart);
  const allDays = eachDayOfInterval({ start: monthStart, end: endOfMonth(monthStart) });
  const join = emp.joinDate || null;

  const denom = ctx.perDayDenominator || 26;
  const perDay = emp.basicSalary / denom;

  // Walk the month day by day: skip days before the employee was hired, and for the days they
  // were employed count working days (excluding weekly-off + holiday — per-day so a holiday that
  // lands on a weekly-off isn't subtracted twice) and the unpaid-day weight from effective status.
  let leaveDays = 0;
  let workingDays = 0;
  let employedDays = 0;
  for (const d of allDays) {
    const ds = format(d, 'yyyy-MM-dd');
    if (join && ds < join) continue; // not yet hired — not employed, not a working day, no pay
    employedDays++;
    const isOff = emp.weeklyOff && format(d, 'EEEE') === emp.weeklyOff;
    const isHol = ctx.holidays.some((h) => h.date === ds);
    if (!isOff && !isHol) workingDays++;
    leaveDays += unpaidWeight(effectiveStatus(emp, ds, ctx));
  }
  leaveDays = Math.round(leaveDays * 100) / 100;
  const deductions = Math.round(leaveDays * perDay);
  // Prorate gross for a partial first month (employed < full month); whole months are unchanged
  // (employedDays === totalDays → gross === basicSalary), and months entirely before the join
  // date compute to 0.
  const grossSalary = Math.round((emp.basicSalary * employedDays) / totalDays);
  const netSalary = grossSalary + Number(phoneRecharge || 0) - deductions;

  return {
    employeeId: emp.id, name: emp.name, role: emp.role,
    basicSalary: emp.basicSalary, workingDays, perDay: Math.round(perDay * 100) / 100,
    leaveDays, deductions, phoneRecharge: Number(phoneRecharge || 0),
    grossSalary, netSalary,
    employedDays, monthDays: totalDays, prorated: employedDays < totalDays,
  };
}

// Expected payday for a given work month "YYYY-MM" → 7th of the following month (ISO date).
function expectedPayday(monthStr) {
  const m = parseISO(`${monthStr}-01`);
  const next = new Date(m.getFullYear(), m.getMonth() + 1, 7);
  return format(next, 'yyyy-MM-dd');
}

// Fetches everything effectiveStatus/computeSalary need for one calendar month, all
// employees: attendance scoped to the month, leaves scoped to ranges overlapping the month
// (a leave can start before or end after the month boundary), holidays/employees fetched
// whole (small tables), plus the salary denominator from settings.
async function loadReportContext(monthStr) {
  const monthStart = `${monthStr}-01`;
  const monthEnd = format(endOfMonth(parseISO(monthStart)), 'yyyy-MM-dd');
  const [employeeRows, attendanceRows, leaveRows, holidayRows, settingsRows] = await Promise.all([
    q('SELECT * FROM employees ORDER BY id'),
    q('SELECT * FROM attendance WHERE date BETWEEN $1::date AND $2::date', [monthStart, monthEnd]),
    q('SELECT * FROM leaves WHERE start_date <= $2::date AND end_date >= $1::date', [monthStart, monthEnd]),
    q('SELECT * FROM holidays'),
    q('SELECT company FROM settings WHERE id = true'),
  ]);
  const employees = employeeRows.map(mapEmployee);
  const attendance = attendanceRows.map(mapAttendance);
  const leaves = leaveRows.map(mapLeave);
  const holidays = holidayRows.map(mapHoliday);
  return {
    employees, attendance, leaves, holidays,
    idx: attIndex(attendance),
    perDayDenominator: settingsRows[0]?.company?.perDayDenominator || 26,
  };
}

// "2026-05" → "May 2026"
function workMonthLabel(monthStr) {
  return format(parseISO(`${monthStr}-01`), 'MMMM yyyy');
}

// ── App ────────────────────────────────────────────────────────────────────
const app = express();
app.use(express.json());

// ── Auth ───────────────────────────────────────────────────────────────────
// Shared-password gate for internet exposure (via Cloudflare Tunnel). Sessions are an
// in-memory token set — losing them on restart (forcing re-login) is fine for a handful
// of trusted users and avoids adding a session-store dependency.
if (!process.env.APP_PASSWORD) {
  err('APP_PASSWORD env var is not set — refusing to start a publicly reachable server with no password.');
  process.exit(1);
}
app.set('trust proxy', 1); // trust X-Forwarded-Proto from Cloudflare/cloudflared so Secure cookies work

const sessions = new Set();
const COOKIE_NAME = 'urvar_session';

function getCookie(req, name) {
  const header = req.headers.cookie || '';
  const match = header.split(';').map((s) => s.trim()).find((c) => c.startsWith(`${name}=`));
  return match ? decodeURIComponent(match.slice(name.length + 1)) : null;
}

const loginPage = (showError) => `<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Urvar HR — Sign in</title>
<style>
  body { font-family: -apple-system, BlinkMacSystemFont, sans-serif; background: #F5F3EE; display: flex;
         align-items: center; justify-content: center; height: 100vh; margin: 0; }
  form { background: #fff; border: 1px solid #E2DDD4; border-radius: 14px; padding: 32px; width: 280px;
         box-shadow: 0 1px 3px rgba(26,24,20,.06), 0 4px 12px rgba(26,24,20,.04); text-align: center; }
  .logo { width: 76px; height: auto; margin: 0 auto 16px; display: block; }
  h1 { font-size: 18px; margin: 0 0 16px; color: #1B3A4B; }
  input { width: 100%; box-sizing: border-box; padding: 10px; margin-bottom: 12px; border: 1px solid #E2DDD4;
          border-radius: 8px; font-size: 16px; text-align: left; }
  button { width: 100%; padding: 10px; background: #1B3A4B; color: #fff; border: none; border-radius: 8px;
           font-size: 14px; cursor: pointer; }
  .err { color: #A4262C; font-size: 13px; margin-bottom: 12px; }
</style></head>
<body>
  <form method="POST" action="/login">
    <img class="logo" src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAABREAAAYkCAYAAAB9XUicAAAACXBIWXMAAC4jAAAuIwF4pT92AAAGAGlUWHRYTUw6Y29tLmFkb2JlLnhtcAAAAAAAPD94cGFja2V0IGJlZ2luPSLvu78iIGlkPSJXNU0wTXBDZWhpSHpyZVN6TlRjemtjOWQiPz4gPHg6eG1wbWV0YSB4bWxuczp4PSJhZG9iZTpuczptZXRhLyIgeDp4bXB0az0iQWRvYmUgWE1QIENvcmUgNS42LWMxNDUgNzkuMTYzNDk5LCAyMDE4LzA4LzEzLTE2OjQwOjIyICAgICAgICAiPiA8cmRmOlJERiB4bWxuczpyZGY9Imh0dHA6Ly93d3cudzMub3JnLzE5OTkvMDIvMjItcmRmLXN5bnRheC1ucyMiPiA8cmRmOkRlc2NyaXB0aW9uIHJkZjphYm91dD0iIiB4bWxuczp4bXA9Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC8iIHhtbG5zOmRjPSJodHRwOi8vcHVybC5vcmcvZGMvZWxlbWVudHMvMS4xLyIgeG1sbnM6cGhvdG9zaG9wPSJodHRwOi8vbnMuYWRvYmUuY29tL3Bob3Rvc2hvcC8xLjAvIiB4bWxuczp4bXBNTT0iaHR0cDovL25zLmFkb2JlLmNvbS94YXAvMS4wL21tLyIgeG1sbnM6c3RFdnQ9Imh0dHA6Ly9ucy5hZG9iZS5jb20veGFwLzEuMC9zVHlwZS9SZXNvdXJjZUV2ZW50IyIgeG1wOkNyZWF0b3JUb29sPSJBZG9iZSBQaG90b3Nob3AgQ0MgMjAxOSAoTWFjaW50b3NoKSIgeG1wOkNyZWF0ZURhdGU9IjIwMjMtMDMtMjFUMjA6MzM6NDArMDU6MzAiIHhtcDpNb2RpZnlEYXRlPSIyMDIzLTA3LTIwVDE2OjQ1OjEzKzA1OjMwIiB4bXA6TWV0YWRhdGFEYXRlPSIyMDIzLTA3LTIwVDE2OjQ1OjEzKzA1OjMwIiBkYzpmb3JtYXQ9ImltYWdlL3BuZyIgcGhvdG9zaG9wOkNvbG9yTW9kZT0iMyIgcGhvdG9zaG9wOklDQ1Byb2ZpbGU9InNSR0IgSUVDNjE5NjYtMi4xIiB4bXBNTTpJbnN0YW5jZUlEPSJ4bXAuaWlkOjllOTU0MzFiLWZmMTctNDI2My04Y2QzLWQwMGU2OGExNTQ3YyIgeG1wTU06RG9jdW1lbnRJRD0iYWRvYmU6ZG9jaWQ6cGhvdG9zaG9wOjk0YTE0ZDczLWMyOGYtM2E0YS04ZTJjLTNlNzBlYWIyYzdjMCIgeG1wTU06T3JpZ2luYWxEb2N1bWVudElEPSJ4bXAuZGlkOjA1NzIyMWY5LWNjMWUtNGJjMC05MDc2LWYzOTJiMTVlZjViNiI+IDx4bXBNTTpIaXN0b3J5PiA8cmRmOlNlcT4gPHJkZjpsaSBzdEV2dDphY3Rpb249ImNyZWF0ZWQiIHN0RXZ0Omluc3RhbmNlSUQ9InhtcC5paWQ6MDU3MjIxZjktY2MxZS00YmMwLTkwNzYtZjM5MmIxNWVmNWI2IiBzdEV2dDp3aGVuPSIyMDIzLTAzLTIxVDIwOjMzOjQwKzA1OjMwIiBzdEV2dDpzb2Z0d2FyZUFnZW50PSJBZG9iZSBQaG90b3Nob3AgQ0MgMjAxOSAoTWFjaW50b3NoKSIvPiA8cmRmOmxpIHN0RXZ0OmFjdGlvbj0ic2F2ZWQiIHN0RXZ0Omluc3RhbmNlSUQ9InhtcC5paWQ6OWU5NTQzMWItZmYxNy00MjYzLThjZDMtZDAwZTY4YTE1NDdjIiBzdEV2dDp3aGVuPSIyMDIzLTA3LTIwVDE2OjQ1OjEzKzA1OjMwIiBzdEV2dDpzb2Z0d2FyZUFnZW50PSJBZG9iZSBQaG90b3Nob3AgQ0MgMjAxOSAoTWFjaW50b3NoKSIgc3RFdnQ6Y2hhbmdlZD0iLyIvPiA8L3JkZjpTZXE+IDwveG1wTU06SGlzdG9yeT4gPC9yZGY6RGVzY3JpcHRpb24+IDwvcmRmOlJERj4gPC94OnhtcG1ldGE+IDw/eHBhY2tldCBlbmQ9InIiPz77TbleAACe60lEQVR4nOz9TVJbabY+bi9XnD5oBOY3AqjOq6ZV/b/CVIT7kANwFDWCVI4gyfAATPYdUTg0gJKbah3lCI4YgfAI/Da0MRjDRgLtvfbHdUUQaTttdEdkGqFb63nWq/3/7/93HhFHAZBruZrOT7NDAECTDMbDo4g4T44BAPTX2Wo6X0RE/E+sC8Q3mWkAIuLNYDwMRSIA3FpN54vBeHgeERcRsZebBgDoof2bH/wtMQTAfSeD8fAiOwQANMlqOr+MiFFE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" alt="Urvar">
    <h1>Urvar HR</h1>
    ${showError ? '<div class="err">Incorrect password.</div>' : ''}
    <input type="password" name="password" placeholder="Password" autofocus required>
    <button type="submit">Sign in</button>
  </form>
</body></html>`;

app.get('/login', (req, res) => res.send(loginPage(req.query.error)));

app.post('/login', express.urlencoded({ extended: false }), (req, res) => {
  const submitted = Buffer.from(req.body?.password || '');
  const expected = Buffer.from(process.env.APP_PASSWORD);
  const valid = submitted.length === expected.length && crypto.timingSafeEqual(submitted, expected);
  if (!valid) return res.redirect('/login?error=1');
  const token = crypto.randomBytes(32).toString('hex');
  sessions.add(token);
  res.cookie(COOKIE_NAME, token, {
    httpOnly: true,
    secure: req.protocol === 'https',
    sameSite: 'lax',
    maxAge: 1000 * 60 * 60 * 24 * 30,
    path: '/',
  });
  res.redirect('/');
});

app.get('/logout', (req, res) => {
  sessions.delete(getCookie(req, COOKIE_NAME));
  res.clearCookie(COOKIE_NAME, { path: '/' });
  res.redirect('/login');
});

app.use((req, res, next) => {
  if (req.path === '/login') return next();
  const token = getCookie(req, COOKIE_NAME);
  if (token && sessions.has(token)) return next();
  if (req.path.startsWith('/api/')) return fail(res, 'Unauthorized', 401);
  return res.redirect('/login');
});

app.use(express.static(path.join(__dirname, 'public')));

const wrap = (fn) => async (req, res) => {
  try {
    await fn(req, res);
  } catch (e) {
    err(`${req.method} ${req.originalUrl}:`, e);
    if (e.code === '23505') {
      const msg = e.constraint === 'payments_employee_id_work_month_key'
        ? 'A payment for that month is already recorded for this employee — edit that record instead.'
        : 'That record already exists.';
      return fail(res, msg, 409);
    }
    if (e.code === '23503') {
      return fail(res, 'Cannot delete: other records (attendance, leaves, or payments) still reference this employee.', 409);
    }
    if (e.code === '23514') return fail(res, 'Invalid value submitted.', 400);
    fail(res, e.message || 'Server error', 500);
  }
};

// ── Attendance ─────────────────────────────────────────────────────────────
app.get('/api/attendance', wrap(async (req, res) => {
  const { date, employeeId, month, status } = req.query;
  const clauses = [];
  const params = [];
  if (date) { params.push(date); clauses.push(`date = $${params.length}::date`); }
  if (employeeId) { params.push(employeeId); clauses.push(`employee_id = $${params.length}`); }
  if (month) { params.push(`${month}%`); clauses.push(`date::text LIKE $${params.length}`); }
  if (status) { params.push(status); clauses.push(`status = $${params.length}`); }
  const where = clauses.length ? `WHERE ${clauses.join(' AND ')}` : '';
  const rows = await q(`SELECT * FROM attendance ${where}`, params);
  ok(res, rows.map(mapAttendance));
}));

app.post('/api/attendance', wrap(async (req, res) => {
  const { employeeId, date, status, shift = null, leaveType = null, notes = '' } = req.body;
  if (!employeeId || !date || !status) return fail(res, 'employeeId, date and status are required');
  const rows = await q(
    `INSERT INTO attendance (employee_id, date, status, shift, leave_type, notes)
     VALUES ($1,$2,$3,$4,$5,$6)
     ON CONFLICT (employee_id, date) DO UPDATE SET
       status = EXCLUDED.status, shift = EXCLUDED.shift, leave_type = EXCLUDED.leave_type,
       notes = EXCLUDED.notes, marked_at = now(), marked_by = 'admin'
     RETURNING *`,
    [employeeId, date, status, shift, leaveType, notes]
  );
  ok(res, mapAttendance(rows[0]));
}));

// Upsert a whole day's marks in one request (one round trip) — used by the Attendance page's
// "Save all". Same per-record semantics as POST /api/attendance, batched in one transaction.
app.post('/api/attendance/bulk', wrap(async (req, res) => {
  const { date, records } = req.body;
  if (!date || !Array.isArray(records) || !records.length) return fail(res, 'date and a non-empty records array are required');
  for (const r of records) {
    if (!r.employeeId || !r.status) return fail(res, 'each record needs employeeId and status');
  }
  const client = await pool.connect();
  try {
    await client.query('BEGIN');
    const saved = [];
    for (const r of records) {
      const { rows } = await client.query(
        `INSERT INTO attendance (employee_id, date, status, shift, leave_type, notes)
         VALUES ($1,$2,$3,$4,$5,$6)
         ON CONFLICT (employee_id, date) DO UPDATE SET
           status = EXCLUDED.status, shift = EXCLUDED.shift, leave_type = EXCLUDED.leave_type,
           notes = EXCLUDED.notes, marked_at = now(), marked_by = 'admin'
         RETURNING *`,
        [r.employeeId, date, r.status, r.shift ?? null, r.leaveType ?? null, r.notes || '']
      );
      saved.push(mapAttendance(rows[0]));
    }
    await client.query('COMMIT');
    ok(res, saved);
  } catch (e) {
    await client.query('ROLLBACK');
    throw e;
  } finally {
    client.release();
  }
}));

app.put('/api/attendance/:id', wrap(async (req, res) => {
  const existingRows = await q('SELECT * FROM attendance WHERE id = $1', [req.params.id]);
  if (!existingRows.length) return fail(res, 'Attendance record not found', 404);
  const rec = mapAttendance(existingRows[0]);
  const { status, shift, leaveType, notes } = req.body;
  const merged = {
    status: status ?? rec.status, shift: shift ?? rec.shift,
    leaveType: leaveType ?? rec.leaveType, notes: notes ?? rec.notes,
  };
  const rows = await q(
    `UPDATE attendance SET status=$2, shift=$3, leave_type=$4, notes=$5, marked_at=now()
     WHERE id=$1 RETURNING *`,
    [req.params.id, merged.status, merged.shift, merged.leaveType, merged.notes]
  );
  ok(res, mapAttendance(rows[0]));
}));

app.delete('/api/attendance/:id', wrap(async (req, res) => {
  const rows = await q('DELETE FROM attendance WHERE id = $1 RETURNING *', [req.params.id]);
  if (!rows.length) return fail(res, 'Attendance record not found', 404);
  ok(res, mapAttendance(rows[0]));
}));

// ── Employees ──────────────────────────────────────────────────────────────
app.get('/api/employees', wrap(async (req, res) => {
  ok(res, (await q('SELECT * FROM employees ORDER BY id')).map(mapEmployee));
}));

app.post('/api/employees', wrap(async (req, res) => {
  const {
    name, role = '', weeklyOff = 'Sunday', basicSalary = 0, phone = '', joinDate = format(new Date(), 'yyyy-MM-dd'),
    address = '', pan = '', aadhaar = '', bankAccount = '', bankIfsc = '',
  } = req.body;
  if (!name) return fail(res, 'name is required');
  const rows = await q(
    `INSERT INTO employees (id, name, role, weekly_off, basic_salary, phone, join_date,
       address, pan, aadhaar, bank_account, bank_ifsc)
     VALUES ('EMP' || lpad(nextval('employee_id_seq')::text, 3, '0'), $1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)
     RETURNING *`,
    [name, role, weeklyOff || null, Number(basicSalary) || 0, phone, joinDate,
     address, pan, aadhaar, bankAccount, bankIfsc]
  );
  ok(res, mapEmployee(rows[0]));
}));

app.put('/api/employees/:id', wrap(async (req, res) => {
  const existingRows = await q('SELECT * FROM employees WHERE id = $1', [req.params.id]);
  if (!existingRows.length) return fail(res, 'Employee not found', 404);
  const emp = mapEmployee(existingRows[0]);
  const { name, role, weeklyOff, basicSalary, phone, joinDate, address, pan, aadhaar, bankAccount, bankIfsc } = req.body;
  if (name !== undefined) emp.name = name;
  if (role !== undefined) emp.role = role;
  if (weeklyOff !== undefined) emp.weeklyOff = weeklyOff || null;
  if (basicSalary !== undefined) emp.basicSalary = Number(basicSalary) || 0;
  if (phone !== undefined) emp.phone = phone;
  if (joinDate !== undefined) emp.joinDate = joinDate;
  if (address !== undefined) emp.address = address;
  if (pan !== undefined) emp.pan = pan;
  if (aadhaar !== undefined) emp.aadhaar = aadhaar;
  if (bankAccount !== undefined) emp.bankAccount = bankAccount;
  if (bankIfsc !== undefined) emp.bankIfsc = bankIfsc;
  const rows = await q(
    `UPDATE employees SET name=$2, role=$3, weekly_off=$4, basic_salary=$5, phone=$6, join_date=$7,
       address=$8, pan=$9, aadhaar=$10, bank_account=$11, bank_ifsc=$12
     WHERE id=$1 RETURNING *`,
    [emp.id, emp.name, emp.role, emp.weeklyOff, emp.basicSalary, emp.phone, emp.joinDate,
     emp.address, emp.pan, emp.aadhaar, emp.bankAccount, emp.bankIfsc]
  );
  ok(res, mapEmployee(rows[0]));
}));

app.delete('/api/employees/:id', wrap(async (req, res) => {
  const rows = await q('DELETE FROM employees WHERE id = $1 RETURNING *', [req.params.id]);
  if (!rows.length) return fail(res, 'Employee not found', 404);
  ok(res, mapEmployee(rows[0]));
}));

// Printable documents (contract, payslip) — server-rendered standalone HTML pages, same
// template-literal-returning-function shape as loginPage() above, viewed via window.open()
// and turned into a PDF by the owner's browser print dialog (no PDF library dependency).
const ESCAPE_MAP = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ESCAPE_MAP[c]);
const inr = (n) => '₹' + Number(n || 0).toLocaleString('en-IN');
const PRINT_STYLE = `
  body { font-family: Georgia, 'Times New Roman', serif; color: #1B3A4B; max-width: 720px; margin: 40px auto; padding: 0 24px; line-height: 1.6; }
  h1 { font-size: 20px; text-align: center; margin: 0 0 4px; }
  .sub { text-align: center; color: #6B6255; font-size: 13px; margin-bottom: 20px; }
  h2 { font-size: 13px; text-transform: uppercase; letter-spacing: .04em; color: #6B6255;
       border-bottom: 1px solid #E2DDD4; padding-bottom: 4px; margin-top: 26px; }
  .row { display: flex; gap: 20px; margin: 5px 0; }
  .row .label { width: 170px; color: #6B6255; flex-shrink: 0; }
  .blank { color: #999; font-style: italic; }
  table { width: 100%; border-collapse: collapse; margin-top: 8px; }
  td { padding: 5px 0; font-size: 14px; }
  td.label { color: #6B6255; }
  td.num { text-align: right; font-variant-numeric: tabular-nums; }
  tr.total td { border-top: 1px solid #1B3A4B; font-weight: bold; padding-top: 9px; }
  .sig { display: flex; justify-content: space-between; margin-top: 56px; }
  .sig div { width: 45%; font-size: 13px; }
  .sig .line { border-top: 1px solid #1B3A4B; margin-top: 48px; padding-top: 6px; }
  .no-print { text-align: center; margin: 20px 0; }
  .no-print button { padding: 8px 20px; background: #1B3A4B; color: #fff; border: none; border-radius: 8px; font-size: 14px; cursor: pointer; }
  @media print { .no-print { display: none; } body { margin: 0; } }
  @page { size: A4; margin: 20mm; }
`;
const blankField = (v) => (v ? esc(v) : '<span class="blank">Not on file</span>');

function contractHtml(emp, company) {
  const c = company || {};
  const companyName = c.companyName || 'Urvar Natural Private Limited';
  return `<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Employment Contract — ${esc(emp.name)}</title>
<style>${PRINT_STYLE}</style></head>
<body>
  <div class="no-print"><button onclick="window.print()">Print / Save as PDF</button></div>
  <h1>${esc(companyName)}</h1>
  <div class="sub">${blankField(c.companyAddress)}</div>
  <h1 style="margin-top:24px;">Employment Contract</h1>
  <p>This agreement is made between <strong>${esc(companyName)}</strong> ("the Company") and
  <strong>${esc(emp.name)}</strong> ("the Employee") on the terms set out below.</p>

  <h2>Employee Details</h2>
  <div class="row"><div class="label">Employee ID</div><div>${esc(emp.id)}</div></div>
  <div class="row"><div class="label">Name</div><div>${esc(emp.name)}</div></div>
  <div class="row"><div class="label">Address</div><div>${blankField(emp.address)}</div></div>
  <div class="row"><div class="label">PAN</div><div>${blankField(emp.pan)}</div></div>
  <div class="row"><div class="label">Aadhaar</div><div>${blankField(emp.aadhaar)}</div></div>
  <div class="row"><div class="label">Bank Account</div><div>${blankField(emp.bankAccount)}</div></div>
  <div class="row"><div class="label">IFSC</div><div>${blankField(emp.bankIfsc)}</div></div>

  <h2>Terms of Employment</h2>
  <div class="row"><div class="label">Designation</div><div>${blankField(emp.role)}</div></div>
  <div class="row"><div class="label">Date of Joining</div><div>${esc(emp.joinDate)}</div></div>
  <div class="row"><div class="label">Weekly Off</div><div>${emp.weeklyOff ? esc(emp.weeklyOff) : 'As per Company schedule'}</div></div>
  <div class="row"><div class="label">Basic Salary</div><div>${inr(emp.basicSalary)} per month, payable as per Company payroll policy</div></div>

  <h2>Termination</h2>
  <p>Either party may terminate this employment by giving 30 (thirty) days' written notice, or
  payment in lieu thereof, except in cases of misconduct where the Company may terminate
  employment with immediate effect.</p>

  <h2>Confidentiality</h2>
  <p>The Employee agrees to keep confidential all business, financial, and operational
  information of the Company, both during and after the term of employment, and not to
  disclose such information to any third party without the Company's prior written consent.</p>

  <div class="sig">
    <div><div class="line">${blankField(c.signatoryName)}<br>${esc(c.signatoryTitle || 'Authorized Signatory')}, for the Company</div></div>
    <div><div class="line">${esc(emp.name)}<br>Employee — Signature &amp; Date</div></div>
  </div>
</body></html>`;
}

app.get('/api/employees/:id/contract', wrap(async (req, res) => {
  const rows = await q('SELECT * FROM employees WHERE id = $1', [req.params.id]);
  if (!rows.length) return fail(res, 'Employee not found', 404);
  const emp = mapEmployee(rows[0]);
  const settingsRows = await q('SELECT company FROM settings WHERE id = true');
  res.send(contractHtml(emp, settingsRows[0]?.company));
}));

// ── Leaves ─────────────────────────────────────────────────────────────────
app.get('/api/leaves', wrap(async (req, res) => {
  const { employeeId, year } = req.query;
  const clauses = [];
  const params = [];
  if (employeeId) { params.push(employeeId); clauses.push(`employee_id = $${params.length}`); }
  if (year) {
    params.push(`${year}%`);
    clauses.push(`(start_date::text LIKE $${params.length} OR end_date::text LIKE $${params.length})`);
  }
  const where = clauses.length ? `WHERE ${clauses.join(' AND ')}` : '';
  ok(res, (await q(`SELECT * FROM leaves ${where}`, params)).map(mapLeave));
}));

function computeDays(startDate, endDate, override) {
  if (override !== undefined && override !== null && override !== '') return Number(override);
  return differenceInCalendarDays(parseISO(endDate), parseISO(startDate)) + 1;
}

app.post('/api/leaves', wrap(async (req, res) => {
  const { employeeId, startDate, endDate, leaveType, days, notes = '', status = 'approved' } = req.body;
  if (!employeeId || !startDate || !endDate || !leaveType) return fail(res, 'employeeId, startDate, endDate and leaveType are required');
  const rows = await q(
    `INSERT INTO leaves (employee_id, start_date, end_date, leave_type, days, notes, status)
     VALUES ($1,$2,$3,$4,$5,$6,$7) RETURNING *`,
    [employeeId, startDate, endDate, leaveType, computeDays(startDate, endDate, days), notes, status]
  );
  ok(res, mapLeave(rows[0]));
}));

app.put('/api/leaves/:id', wrap(async (req, res) => {
  const existingRows = await q('SELECT * FROM leaves WHERE id = $1', [req.params.id]);
  if (!existingRows.length) return fail(res, 'Leave entry not found', 404);
  const lv = mapLeave(existingRows[0]);
  const { employeeId, startDate, endDate, leaveType, days, notes, status } = req.body;
  if (employeeId !== undefined) lv.employeeId = employeeId;
  if (startDate !== undefined) lv.startDate = startDate;
  if (endDate !== undefined) lv.endDate = endDate;
  if (leaveType !== undefined) lv.leaveType = leaveType;
  if (notes !== undefined) lv.notes = notes;
  if (status !== undefined) lv.status = status;
  lv.days = computeDays(lv.startDate, lv.endDate, days !== undefined ? days : lv.days);
  const rows = await q(
    `UPDATE leaves SET employee_id=$2, start_date=$3, end_date=$4, leave_type=$5, days=$6, notes=$7, status=$8
     WHERE id=$1 RETURNING *`,
    [lv.id, lv.employeeId, lv.startDate, lv.endDate, lv.leaveType, lv.days, lv.notes, lv.status]
  );
  ok(res, mapLeave(rows[0]));
}));

app.delete('/api/leaves/:id', wrap(async (req, res) => {
  const rows = await q('DELETE FROM leaves WHERE id = $1 RETURNING *', [req.params.id]);
  if (!rows.length) return fail(res, 'Leave entry not found', 404);
  ok(res, mapLeave(rows[0]));
}));

// ── Payments ───────────────────────────────────────────────────────────────
app.get('/api/payments', wrap(async (req, res) => {
  const { employeeId, month } = req.query;
  const clauses = [];
  const params = [];
  if (employeeId) { params.push(employeeId); clauses.push(`employee_id = $${params.length}`); }
  if (month) { params.push(`${month}%`); clauses.push(`paid_date::text LIKE $${params.length}`); }
  const where = clauses.length ? `WHERE ${clauses.join(' AND ')}` : '';
  ok(res, (await q(`SELECT * FROM payments ${where}`, params)).map(mapPayment));
}));

app.post('/api/payments', wrap(async (req, res) => {
  const b = req.body;
  if (!b.employeeId || !b.workMonth || !b.paidDate) return fail(res, 'employeeId, workMonth and paidDate are required');
  const netSalary = Number(b.netSalary ?? 0);
  const amountPaid = Number(b.amountPaid ?? 0);
  const partial = amountPaid < netSalary;
  const balance = Math.max(0, netSalary - amountPaid);
  const rows = await q(
    `INSERT INTO payments (employee_id, work_month, paid_date, basic_salary, leave_days, deductions,
       phone_recharge, gross_salary, net_salary, amount_paid, balance, due_date, payment_type, notes)
     VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14) RETURNING *`,
    [b.employeeId, b.workMonth, b.paidDate, Number(b.basicSalary ?? 0), Number(b.leaveDays ?? 0),
     Number(b.deductions ?? 0), Number(b.phoneRecharge ?? 0), Number(b.grossSalary ?? b.basicSalary ?? 0),
     netSalary, amountPaid, balance,
     partial ? format(addDays(parseISO(b.paidDate), 3), 'yyyy-MM-dd') : null,
     partial ? 'partial' : 'full', b.notes || '']
  );
  ok(res, mapPayment(rows[0]));
}));

app.put('/api/payments/:id', wrap(async (req, res) => {
  const existingRows = await q('SELECT * FROM payments WHERE id = $1', [req.params.id]);
  if (!existingRows.length) return fail(res, 'Payment not found', 404);
  const p = mapPayment(existingRows[0]);
  const fields = ['workMonth', 'paidDate', 'basicSalary', 'leaveDays', 'deductions', 'phoneRecharge', 'grossSalary', 'netSalary', 'amountPaid', 'notes'];
  for (const f of fields) if (req.body[f] !== undefined) p[f] = req.body[f];
  const partial = Number(p.amountPaid) < Number(p.netSalary);
  p.balance = Math.max(0, Number(p.netSalary) - Number(p.amountPaid));
  p.paymentType = partial ? 'partial' : 'full';
  if (partial && !p.dueDate) p.dueDate = format(addDays(parseISO(p.paidDate), 3), 'yyyy-MM-dd');
  if (!partial) p.dueDate = null;
  const rows = await q(
    `UPDATE payments SET work_month=$2, paid_date=$3, basic_salary=$4, leave_days=$5, deductions=$6,
       phone_recharge=$7, gross_salary=$8, net_salary=$9, amount_paid=$10, balance=$11, due_date=$12,
       payment_type=$13, notes=$14
     WHERE id=$1 RETURNING *`,
    [p.id, p.workMonth, p.paidDate, p.basicSalary, p.leaveDays, p.deductions, p.phoneRecharge,
     p.grossSalary, p.netSalary, p.amountPaid, p.balance, p.dueDate, p.paymentType, p.notes]
  );
  ok(res, mapPayment(rows[0]));
}));

app.delete('/api/payments/:id', wrap(async (req, res) => {
  const rows = await q('DELETE FROM payments WHERE id = $1 RETURNING *', [req.params.id]);
  if (!rows.length) return fail(res, 'Payment not found', 404);
  ok(res, mapPayment(rows[0]));
}));

// Payslip — renders the STORED payment row only, never recomputed via computeSalary().
// Payment records are frozen snapshots of what was actually paid (see CLAUDE.md); a payslip
// must match that historical record exactly, even if attendance/leave data changes later.
function payslipHtml(payment, emp, company) {
  const c = company || {};
  const companyName = c.companyName || 'Urvar Natural Private Limited';
  return `<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Payslip — ${esc(emp.name)} — ${esc(payment.workMonth)}</title>
<style>${PRINT_STYLE}</style></head>
<body>
  <div class="no-print"><button onclick="window.print()">Print / Save as PDF</button></div>
  <h1>${esc(companyName)}</h1>
  <div class="sub">${blankField(c.companyAddress)}</div>
  <h1 style="margin-top:24px;">Payslip — ${esc(payment.workMonth)}</h1>

  <h2>Employee</h2>
  <table>
    <tr><td class="label">Employee ID</td><td>${esc(emp.id)}</td></tr>
    <tr><td class="label">Name</td><td>${esc(emp.name)}</td></tr>
    <tr><td class="label">Designation</td><td>${blankField(emp.role)}</td></tr>
    <tr><td class="label">Bank Account</td><td>${blankField(emp.bankAccount)}${emp.bankIfsc ? ' (IFSC ' + esc(emp.bankIfsc) + ')' : ''}</td></tr>
  </table>

  <h2>Salary Details</h2>
  <table>
    <tr><td class="label">Basic Salary</td><td class="num">${inr(payment.basicSalary)}</td></tr>
    <tr><td class="label">Phone Recharge</td><td class="num">${inr(payment.phoneRecharge)}</td></tr>
    <tr><td class="label">Gross Salary</td><td class="num">${inr(payment.grossSalary)}</td></tr>
    <tr><td class="label">Leave / Deduction Days</td><td class="num">${payment.leaveDays}</td></tr>
    <tr><td class="label">Deductions</td><td class="num">−${inr(payment.deductions)}</td></tr>
    <tr class="total"><td>Net Salary</td><td class="num">${inr(payment.netSalary)}</td></tr>
    <tr><td class="label">Amount Paid</td><td class="num">${inr(payment.amountPaid)}</td></tr>
    ${payment.paymentType === 'partial'
      ? `<tr><td class="label">Balance Due</td><td class="num">${inr(payment.balance)}${payment.dueDate ? ' by ' + esc(payment.dueDate) : ''}</td></tr>`
      : ''}
  </table>

  <h2>Payment</h2>
  <table>
    <tr><td class="label">Paid On</td><td>${esc(payment.paidDate)}</td></tr>
    <tr><td class="label">Payment Type</td><td>${payment.paymentType === 'partial' ? 'Partial' : 'Full'}</td></tr>
    ${payment.notes ? `<tr><td class="label">Notes</td><td>${esc(payment.notes)}</td></tr>` : ''}
  </table>
</body></html>`;
}

app.get('/api/payments/:id/payslip', wrap(async (req, res) => {
  const rows = await q('SELECT * FROM payments WHERE id = $1', [req.params.id]);
  if (!rows.length) return fail(res, 'Payment not found', 404);
  const payment = mapPayment(rows[0]);
  const empRows = await q('SELECT * FROM employees WHERE id = $1', [payment.employeeId]);
  const emp = mapEmployee(empRows[0]);
  const settingsRows = await q('SELECT company FROM settings WHERE id = true');
  res.send(payslipHtml(payment, emp, settingsRows[0]?.company));
}));

// ── Reports ────────────────────────────────────────────────────────────────
app.get('/api/reports/monthly', wrap(async (req, res) => {
  const month = req.query.month || format(new Date(), 'yyyy-MM');
  const ctx = await loadReportContext(month);
  const days = eachDayOfInterval({ start: parseISO(`${month}-01`), end: endOfMonth(parseISO(`${month}-01`)) })
    .map((d) => format(d, 'yyyy-MM-dd'));
  const employees = ctx.employees.map((emp) => {
    const grid = {};
    const summary = { present: 0, half_day: 0, on_leave: 0, absent: 0, weekly_off: 0, holiday: 0, unmarked: 0 };
    for (const d of days) {
      const eff = effectiveStatus(emp, d, ctx);
      grid[d] = { status: eff.status, shift: eff.shift || null, leaveType: eff.leaveType || null };
      if (summary[eff.status] !== undefined) summary[eff.status]++;
    }
    return { employeeId: emp.id, name: emp.name, role: emp.role, grid, summary };
  });
  ok(res, { month, days, employees });
}));

app.get('/api/reports/salary', wrap(async (req, res) => {
  const month = req.query.month || format(new Date(), 'yyyy-MM');
  const ctx = await loadReportContext(month);
  const label = workMonthLabel(month);
  const paymentsRows = (await q('SELECT * FROM payments WHERE work_month = $1', [label])).map(mapPayment);
  const rows = ctx.employees.map((emp) => {
    const existing = paymentsRows.find((p) => p.employeeId === emp.id);
    return { ...computeSalary(emp, month, existing?.phoneRecharge || 0, ctx), payment: existing || null, expectedPayday: expectedPayday(month) };
  });
  ok(res, { month, workMonth: label, expectedPayday: expectedPayday(month), rows });
}));

app.get('/api/reports/leaves', wrap(async (req, res) => {
  const year = req.query.year || String(new Date().getFullYear());
  const codes = LEAVE_TYPES.map((t) => t.code);
  const employees = (await q('SELECT * FROM employees ORDER BY id')).map(mapEmployee);
  const leaves = (await q(
    'SELECT * FROM leaves WHERE start_date::text LIKE $1 OR end_date::text LIKE $1',
    [`${year}%`]
  )).map(mapLeave);
  const result = employees.map((emp) => {
    const byType = Object.fromEntries(codes.map((c) => [c, 0]));
    let total = 0;
    for (const lv of leaves) {
      if (lv.employeeId !== emp.id) continue;
      byType[lv.leaveType] = (byType[lv.leaveType] || 0) + lv.days;
      total += lv.days;
    }
    return { employeeId: emp.id, name: emp.name, byType, total };
  });
  ok(res, { year, leaveTypes: LEAVE_TYPES, employees: result });
}));

// Excel export
const STATUS_XLSX = {
  present:    { label: 'P',  color: 'D5F5E3' },
  half_day:   { label: 'HD', color: 'FCE4D6' },
  absent:     { label: 'Ab', color: 'F8CBAD' },
  weekly_off: { label: 'WO', color: 'E2DDD4' },
  holiday:    { label: 'H',  color: 'BDD7EE' },
  on_leave:   { label: 'L',  color: 'FFEB9C' },
  unmarked:   { label: '',   color: 'FFFFFF' },
};
const shiftLabel = (s) => (s === 'morning' ? '½M' : s === 'afternoon' ? '½A' : '');

app.get('/api/reports/export', wrap(async (req, res) => {
  const month = req.query.month || format(new Date(), 'yyyy-MM');
  const label = workMonthLabel(month);
  const days = eachDayOfInterval({ start: parseISO(`${month}-01`), end: endOfMonth(parseISO(`${month}-01`)) });
  const ctx = await loadReportContext(month);
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Urvar HR';

  // Attendance sheet
  const ws = wb.addWorksheet(`Attendance ${format(parseISO(`${month}-01`), 'MMM yyyy')}`);
  const header = ['Employee', ...days.map((d) => format(d, 'd'))];
  ws.addRow(header);
  ws.getRow(1).font = { bold: true };
  ws.getColumn(1).width = 20;
  ctx.employees.forEach((emp) => {
    const effs = days.map((d) => effectiveStatus(emp, format(d, 'yyyy-MM-dd'), ctx));
    const cells = [emp.name, ...effs.map((eff) => {
      let text = STATUS_XLSX[eff.status]?.label ?? '';
      if (eff.status === 'on_leave' && eff.leaveType) text = eff.leaveType;
      if (eff.status === 'present' && eff.shift && eff.shift !== 'full') text = shiftLabel(eff.shift);
      return text;
    })];
    const row = ws.addRow(cells);
    effs.forEach((eff, i) => {
      let color = STATUS_XLSX[eff.status]?.color ?? 'FFFFFF';
      if (eff.status === 'on_leave' && eff.leaveType) {
        const lt = LEAVE_TYPES.find((t) => t.code === eff.leaveType);
        if (lt) color = lt.color.replace('#', '');
      }
      const cell = row.getCell(i + 2);
      cell.alignment = { horizontal: 'center' };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${color}` } };
    });
  });

  // Salary sheet
  const ss = wb.addWorksheet(`Salary ${format(parseISO(`${month}-01`), 'MMM yyyy')}`);
  ss.addRow([`Salary — ${label}`]);
  ss.getRow(1).font = { bold: true, size: 14 };
  const sHeader = ['Employee', 'Basic', 'Working Days', 'Per Day', 'Unpaid Days', 'Deductions', 'Phone Recharge', 'Net Salary'];
  ss.addRow([]);
  ss.addRow(sHeader);
  ss.getRow(3).font = { bold: true };
  ss.getColumn(1).width = 20;
  ctx.employees.forEach((emp) => {
    const s = computeSalary(emp, month, 0, ctx);
    ss.addRow([s.name, s.basicSalary, s.workingDays, s.perDay, s.leaveDays, s.deductions, s.phoneRecharge, s.netSalary]);
  });

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="Urvar_${month}.xlsx"`);
  await wb.xlsx.write(res);
  res.end();
}));

// ── Holidays ───────────────────────────────────────────────────────────────
app.get('/api/holidays', wrap(async (req, res) => {
  const { year } = req.query;
  const clauses = [];
  const params = [];
  if (year) { params.push(`${year}%`); clauses.push(`date::text LIKE $${params.length}`); }
  const where = clauses.length ? `WHERE ${clauses.join(' AND ')}` : '';
  ok(res, (await q(`SELECT * FROM holidays ${where} ORDER BY date`, params)).map(mapHoliday));
}));

app.post('/api/holidays', wrap(async (req, res) => {
  const { date, name } = req.body;
  if (!date || !name) return fail(res, 'date and name are required');
  const rows = await q('INSERT INTO holidays (date, name) VALUES ($1,$2) RETURNING *', [date, name]);
  ok(res, mapHoliday(rows[0]));
}));

app.delete('/api/holidays/:id', wrap(async (req, res) => {
  const rows = await q('DELETE FROM holidays WHERE id = $1 RETURNING *', [req.params.id]);
  if (!rows.length) return fail(res, 'Holiday not found', 404);
  ok(res, mapHoliday(rows[0]));
}));

// ── Settings ───────────────────────────────────────────────────────────────
app.get('/api/settings', wrap(async (req, res) => {
  const rows = await q('SELECT company, shifts FROM settings WHERE id = true');
  ok(res, { company: rows[0].company, shifts: rows[0].shifts, leaveTypes: LEAVE_TYPES });
}));

app.put('/api/settings', wrap(async (req, res) => {
  const { shifts, company } = req.body;
  const rows = await q(
    `UPDATE settings SET
       company = CASE WHEN $1::jsonb IS NOT NULL THEN company || $1::jsonb ELSE company END,
       shifts  = CASE WHEN $2::jsonb IS NOT NULL THEN shifts  || $2::jsonb ELSE shifts  END
     WHERE id = true RETURNING company, shifts`,
    [company ? JSON.stringify(company) : null, shifts ? JSON.stringify(shifts) : null]
  );
  ok(res, { company: rows[0].company, shifts: rows[0].shifts, leaveTypes: LEAVE_TYPES });
}));

// ── Start ──────────────────────────────────────────────────────────────────
function lanAddress() {
  const nets = os.networkInterfaces();
  for (const name of Object.keys(nets)) {
    for (const net of nets[name] || []) {
      if (net.family === 'IPv4' && !net.internal) return net.address;
    }
  }
  return 'localhost';
}

try {
  await pool.query('SELECT 1');
  log('Connected to Postgres.');
} catch (e) {
  err('Failed to connect to Postgres:', e.message);
  process.exit(1);
}

app.listen(PORT, () => {
  log(`🌿 Urvar HR running at http://localhost:${PORT}`);
  log(`   On your phone (same Wi-Fi): http://${lanAddress()}:${PORT}`);
});
