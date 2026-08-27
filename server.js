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
const PORT = 3000;

const log = (...a) => console.log(`[${new Date().toISOString()}]`, ...a);
const err = (...a) => console.error(`[${new Date().toISOString()}]`, ...a);

// ── Reference data ────────────────────────────────────────────────────────
const LEAVE_TYPES = [
  { code: 'SL',  name: 'Sick Leave',        paid: 'yes',     color: '#FFC7CE' },
  { code: 'ML',  name: 'Medical Leave',     paid: 'yes',     color: '#FFDAB9' },
  { code: 'PL',  name: 'Personal Leave',    paid: 'yes',     color: '#E8DAEF' },
  { code: 'LWP', name: 'Leave Without Pay', paid: 'no',      color: '#FFEB9C' },
  { code: 'AL',  name: 'Adjusted Leave',    paid: 'yes',     color: '#D9E1F2' },
  { code: 'PUJ', name: 'Puja Leave',        paid: 'yes',     color: '#D5F5E3' },
  { code: 'BRV', name: 'Bereavement',       paid: 'yes',     color: '#F2F3F4' },
  { code: 'HD',  name: 'Half Day',          paid: 'partial', color: '#FCE4D6' },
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
  body { font-family: -apple-system, BlinkMacSystemFont, sans-serif; background: #F4F6F1; display: flex;
         align-items: center; justify-content: center; height: 100vh; margin: 0; }
  form { background: #fff; border: 1px solid #DDE3D6; border-radius: 12px; padding: 32px; width: 280px;
         box-shadow: 0 2px 12px rgba(0,0,0,0.08); }
  h1 { font-size: 18px; margin: 0 0 16px; color: #2F4F2F; }
  input { width: 100%; box-sizing: border-box; padding: 10px; margin-bottom: 12px; border: 1px solid #DDE3D6;
          border-radius: 8px; font-size: 14px; }
  button { width: 100%; padding: 10px; background: #3F7A3F; color: #fff; border: none; border-radius: 8px;
           font-size: 14px; cursor: pointer; }
  .err { color: #B23B3B; font-size: 13px; margin-bottom: 12px; }
</style></head>
<body>
  <form method="POST" action="/login">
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
  const { name, role = '', weeklyOff = 'Sunday', basicSalary = 0, phone = '', joinDate = format(new Date(), 'yyyy-MM-dd') } = req.body;
  if (!name) return fail(res, 'name is required');
  const rows = await q(
    `INSERT INTO employees (id, name, role, weekly_off, basic_salary, phone, join_date)
     VALUES ('EMP' || lpad(nextval('employee_id_seq')::text, 3, '0'), $1,$2,$3,$4,$5,$6)
     RETURNING *`,
    [name, role, weeklyOff || null, Number(basicSalary) || 0, phone, joinDate]
  );
  ok(res, mapEmployee(rows[0]));
}));

app.put('/api/employees/:id', wrap(async (req, res) => {
  const existingRows = await q('SELECT * FROM employees WHERE id = $1', [req.params.id]);
  if (!existingRows.length) return fail(res, 'Employee not found', 404);
  const emp = mapEmployee(existingRows[0]);
  const { name, role, weeklyOff, basicSalary, phone, joinDate } = req.body;
  if (name !== undefined) emp.name = name;
  if (role !== undefined) emp.role = role;
  if (weeklyOff !== undefined) emp.weeklyOff = weeklyOff || null;
  if (basicSalary !== undefined) emp.basicSalary = Number(basicSalary) || 0;
  if (phone !== undefined) emp.phone = phone;
  if (joinDate !== undefined) emp.joinDate = joinDate;
  const rows = await q(
    `UPDATE employees SET name=$2, role=$3, weekly_off=$4, basic_salary=$5, phone=$6, join_date=$7
     WHERE id=$1 RETURNING *`,
    [emp.id, emp.name, emp.role, emp.weeklyOff, emp.basicSalary, emp.phone, emp.joinDate]
  );
  ok(res, mapEmployee(rows[0]));
}));

app.delete('/api/employees/:id', wrap(async (req, res) => {
  const rows = await q('DELETE FROM employees WHERE id = $1 RETURNING *', [req.params.id]);
  if (!rows.length) return fail(res, 'Employee not found', 404);
  ok(res, mapEmployee(rows[0]));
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
