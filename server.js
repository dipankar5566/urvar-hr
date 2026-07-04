// Urvar HR — Attendance, Leave & Salary tracker
// Single-file Express backend. Data persists to data/urvar_attendance.json.

import express from 'express';
import crypto from 'crypto';
import { v4 as uuid } from 'uuid';
import {
  format, parseISO, addDays, eachDayOfInterval,
  endOfMonth, getDaysInMonth, differenceInCalendarDays,
} from 'date-fns';
import ExcelJS from 'exceljs';
import { promises as fs } from 'fs';
import path from 'path';
import os from 'os';
import { fileURLToPath } from 'url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_DIR = path.join(__dirname, 'data');
const DATA_FILE = path.join(DATA_DIR, 'urvar_attendance.json');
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

// ── Seed data (written only if the data file does not yet exist) ───────────
function seedData() {
  const ts = (d) => `${d}T00:00:00.000Z`;
  const employees = [
    { id: 'EMP001', name: 'Poltu Dolui',     role: 'Field Worker', weeklyOff: 'Sunday', basicSalary: 7500, phone: '', joinDate: '2024-01-01' },
    { id: 'EMP002', name: 'KaliCharan Bagdi', role: 'Field Worker', weeklyOff: 'Monday', basicSalary: 6480, phone: '', joinDate: '2024-01-01' },
    { id: 'EMP003', name: 'Sanjoy Roy',       role: 'Field Worker', weeklyOff: 'Sunday', basicSalary: 0,    phone: '', joinDate: '2024-01-01' },
    { id: 'EMP004', name: 'Modon',            role: 'Night Guard',  weeklyOff: null,     basicSalary: 5000, phone: '', joinDate: '2026-05-13' },
  ];

  const leave = (employeeId, startDate, endDate, leaveType, days, notes) => ({
    id: uuid(), employeeId, startDate, endDate, leaveType, days, notes: notes || '',
    status: 'approved', createdAt: ts(startDate),
  });
  const leaves = [
    leave('EMP002', '2026-05-13', '2026-05-14', 'LWP', 2,   'Marriage'),
    leave('EMP002', '2026-05-18', '2026-05-18', 'HD',  0.5, ''),
    leave('EMP001', '2026-03-19', '2026-03-19', 'SL',  1,   ''),
    leave('EMP001', '2026-03-18', '2026-03-18', 'HD',  0.5, ''),
    leave('EMP002', '2026-02-28', '2026-03-01', 'LWP', 2,   ''),
    leave('EMP001', '2026-02-28', '2026-03-01', 'LWP', 2,   ''),
    leave('EMP002', '2026-03-09', '2026-03-09', 'LWP', 1,   ''),
    leave('EMP002', '2026-03-11', '2026-03-11', 'LWP', 1,   ''),
    leave('EMP001', '2026-03-12', '2026-03-12', 'SL',  1,   ''),
  ];

  const payments = [
    {
      id: uuid(), employeeId: 'EMP002', workMonth: 'March 2026', paidDate: '2026-04-01',
      basicSalary: 6480, leaveDays: 0, deductions: 0, phoneRecharge: 0,
      grossSalary: 6480, netSalary: 6480, amountPaid: 6480, balance: 0,
      dueDate: null, paymentType: 'full', notes: '', createdAt: ts('2026-04-01'),
    },
    {
      id: uuid(), employeeId: 'EMP002', workMonth: 'April 2026', paidDate: '2026-05-13',
      basicSalary: 6480, leaveDays: 0, deductions: 0, phoneRecharge: 0,
      grossSalary: 6480, netSalary: 6480, amountPaid: 5000, balance: 1480,
      dueDate: '2026-05-16', paymentType: 'partial', notes: '', createdAt: ts('2026-05-13'),
    },
  ];

  const holidays = [
    { id: uuid(), date: '2026-01-01', name: "New Year's Day" },
    { id: uuid(), date: '2026-08-15', name: 'Independence Day' },
    { id: uuid(), date: '2026-10-02', name: 'Gandhi Jayanti' },
    { id: uuid(), date: '2026-12-25', name: 'Christmas' },
  ];

  const settings = {
    company: { name: 'Urvar Natural Private Limited', currency: '₹', perDayDenominator: 26, paydayOfNextMonth: 7 },
    shifts: {
      morning:   { label: 'Morning',   start: '08:30', end: '12:00', hours: 3.5 },
      afternoon: { label: 'Afternoon', start: '14:30', end: '17:00', hours: 2.5 },
      full:      { label: 'Full Day',  start: '08:30', end: '17:00', hours: 6   },
    },
    leaveTypes: LEAVE_TYPES,
  };

  return { employees, attendance: [], leaves, payments, holidays, settings };
}

// ── Data layer ─────────────────────────────────────────────────────────────
let db = null;

async function loadDB() {
  try {
    await fs.mkdir(DATA_DIR, { recursive: true });
    try {
      const raw = await fs.readFile(DATA_FILE, 'utf8');
      db = JSON.parse(raw);
      // Ensure newer fields exist on older data files.
      db.settings = db.settings || seedData().settings;
      db.settings.leaveTypes = LEAVE_TYPES;
      log('Loaded data from', DATA_FILE);
    } catch (e) {
      if (e.code === 'ENOENT') {
        db = seedData();
        await saveDB();
        log('No data file found — created with seed data at', DATA_FILE);
      } else {
        throw e;
      }
    }
  } catch (e) {
    err('Failed to load database:', e);
    process.exit(1);
  }
}

async function saveDB() {
  // Write to a temp file then atomically rename over the real one. A crash or kill
  // mid-write can only ever damage the throwaway .tmp, never the live database/backup unit.
  const tmp = `${DATA_FILE}.tmp`;
  try {
    await fs.writeFile(tmp, JSON.stringify(db, null, 2), 'utf8');
    await fs.rename(tmp, DATA_FILE);
  } catch (e) {
    err('Failed to save database:', e);
    try { await fs.unlink(tmp); } catch (_) { /* nothing to clean up */ }
    throw e;
  }
}

// ── Helpers ────────────────────────────────────────────────────────────────
const ok   = (res, data) => res.json({ success: true, data });
const fail = (res, message, code = 400) => res.status(code).json({ success: false, error: message });

const weekdayName = (dateStr) => format(parseISO(dateStr), 'EEEE');
const isWeeklyOff = (emp, dateStr) => !!emp.weeklyOff && weekdayName(dateStr) === emp.weeklyOff;
const holidayOn   = (dateStr) => db.holidays.find((h) => h.date === dateStr) || null;
const leaveCovering = (empId, dateStr) =>
  db.leaves.find((l) => l.employeeId === empId && l.startDate <= dateStr && dateStr <= l.endDate) || null;

// Index of stored attendance keyed by "employeeId|date". Build once per request and pass to
// effectiveStatus/computeSalary so report endpoints stay O(days) instead of re-scanning the
// whole attendance array for every employee × day.
function attIndex() {
  const idx = new Map();
  for (const a of db.attendance) idx.set(`${a.employeeId}|${a.date}`, a);
  return idx;
}

// Effective status for a day, factoring in stored marks, leaves, holidays and weekly off.
function effectiveStatus(emp, dateStr, idx = null) {
  const stored = idx
    ? idx.get(`${emp.id}|${dateStr}`)
    : db.attendance.find((a) => a.employeeId === emp.id && a.date === dateStr);
  if (stored) return { ...stored, source: 'marked' };
  const lv = leaveCovering(emp.id, dateStr);
  if (lv) return { status: 'on_leave', shift: null, leaveType: lv.leaveType, source: 'leave' };
  const h = holidayOn(dateStr);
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

function computeSalary(emp, monthStr, phoneRecharge = 0, idx = null) {
  const monthStart = parseISO(`${monthStr}-01`);
  const totalDays = getDaysInMonth(monthStart);
  const allDays = eachDayOfInterval({ start: monthStart, end: endOfMonth(monthStart) });
  const join = emp.joinDate || null;

  const denom = db.settings?.company?.perDayDenominator || 26;
  const perDay = emp.basicSalary / denom;

  // Walk the month day by day: skip days before the employee was hired, and for the days they
  // were employed count working days (excluding weekly-off + holiday — per-day so a holiday that
  // lands on a weekly-off isn't subtracted twice) and the unpaid-day weight from effective status.
  let leaveDays = 0;
  let workingDays = 0;
  let employedDays = 0;
  const index = idx || attIndex();
  for (const d of allDays) {
    const ds = format(d, 'yyyy-MM-dd');
    if (join && ds < join) continue; // not yet hired — not employed, not a working day, no pay
    employedDays++;
    const isOff = emp.weeklyOff && format(d, 'EEEE') === emp.weeklyOff;
    const isHol = db.holidays.some((h) => h.date === ds);
    if (!isOff && !isHol) workingDays++;
    leaveDays += unpaidWeight(effectiveStatus(emp, ds, index));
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
  try { await fn(req, res); }
  catch (e) { err(`${req.method} ${req.originalUrl}:`, e); fail(res, e.message || 'Server error', 500); }
};

// ── Attendance ─────────────────────────────────────────────────────────────
app.get('/api/attendance', wrap(async (req, res) => {
  const { date, employeeId, month, status } = req.query;
  let records = db.attendance;
  if (date) records = records.filter((a) => a.date === date);
  if (employeeId) records = records.filter((a) => a.employeeId === employeeId);
  if (month) records = records.filter((a) => a.date.startsWith(month));
  if (status) records = records.filter((a) => a.status === status);
  ok(res, records);
}));

app.post('/api/attendance', wrap(async (req, res) => {
  const { employeeId, date, status, shift = null, leaveType = null, notes = '' } = req.body;
  if (!employeeId || !date || !status) return fail(res, 'employeeId, date and status are required');
  const now = new Date().toISOString();
  const existing = db.attendance.find((a) => a.employeeId === employeeId && a.date === date);
  if (existing) {
    Object.assign(existing, { status, shift, leaveType, notes, markedAt: now, markedBy: 'admin' });
    await saveDB();
    return ok(res, existing);
  }
  const record = { id: uuid(), employeeId, date, status, shift, leaveType, notes, markedAt: now, markedBy: 'admin' };
  db.attendance.push(record);
  await saveDB();
  ok(res, record);
}));

// Upsert a whole day's marks in one request (one round trip, one file write) — used by the
// Attendance page's "Save all". Same per-record semantics as POST /api/attendance.
app.post('/api/attendance/bulk', wrap(async (req, res) => {
  const { date, records } = req.body;
  if (!date || !Array.isArray(records) || !records.length) return fail(res, 'date and a non-empty records array are required');
  for (const r of records) {
    if (!r.employeeId || !r.status) return fail(res, 'each record needs employeeId and status');
  }
  const now = new Date().toISOString();
  const saved = records.map((r) => {
    const fields = { status: r.status, shift: r.shift ?? null, leaveType: r.leaveType ?? null, notes: r.notes || '', markedAt: now, markedBy: 'admin' };
    const existing = db.attendance.find((a) => a.employeeId === r.employeeId && a.date === date);
    if (existing) { Object.assign(existing, fields); return existing; }
    const rec = { id: uuid(), employeeId: r.employeeId, date, ...fields };
    db.attendance.push(rec);
    return rec;
  });
  await saveDB();
  ok(res, saved);
}));

app.put('/api/attendance/:id', wrap(async (req, res) => {
  const rec = db.attendance.find((a) => a.id === req.params.id);
  if (!rec) return fail(res, 'Attendance record not found', 404);
  const { status, shift, leaveType, notes } = req.body;
  Object.assign(rec, {
    status: status ?? rec.status, shift: shift ?? rec.shift,
    leaveType: leaveType ?? rec.leaveType, notes: notes ?? rec.notes,
    markedAt: new Date().toISOString(),
  });
  await saveDB();
  ok(res, rec);
}));

app.delete('/api/attendance/:id', wrap(async (req, res) => {
  const i = db.attendance.findIndex((a) => a.id === req.params.id);
  if (i === -1) return fail(res, 'Attendance record not found', 404);
  const [removed] = db.attendance.splice(i, 1);
  await saveDB();
  ok(res, removed);
}));

// ── Employees ──────────────────────────────────────────────────────────────
app.get('/api/employees', wrap(async (req, res) => ok(res, db.employees)));

app.post('/api/employees', wrap(async (req, res) => {
  const { name, role = '', weeklyOff = 'Sunday', basicSalary = 0, phone = '', joinDate = format(new Date(), 'yyyy-MM-dd') } = req.body;
  if (!name) return fail(res, 'name is required');
  const nums = db.employees.map((e) => parseInt(e.id.replace('EMP', ''), 10)).filter((n) => !isNaN(n));
  const nextId = `EMP${String((nums.length ? Math.max(...nums) : 0) + 1).padStart(3, '0')}`;
  const emp = { id: nextId, name, role, weeklyOff: weeklyOff || null, basicSalary: Number(basicSalary) || 0, phone, joinDate };
  db.employees.push(emp);
  await saveDB();
  ok(res, emp);
}));

app.put('/api/employees/:id', wrap(async (req, res) => {
  const emp = db.employees.find((e) => e.id === req.params.id);
  if (!emp) return fail(res, 'Employee not found', 404);
  const { name, role, weeklyOff, basicSalary, phone, joinDate } = req.body;
  if (name !== undefined) emp.name = name;
  if (role !== undefined) emp.role = role;
  if (weeklyOff !== undefined) emp.weeklyOff = weeklyOff || null;
  if (basicSalary !== undefined) emp.basicSalary = Number(basicSalary) || 0;
  if (phone !== undefined) emp.phone = phone;
  if (joinDate !== undefined) emp.joinDate = joinDate;
  await saveDB();
  ok(res, emp);
}));

app.delete('/api/employees/:id', wrap(async (req, res) => {
  const i = db.employees.findIndex((e) => e.id === req.params.id);
  if (i === -1) return fail(res, 'Employee not found', 404);
  const [removed] = db.employees.splice(i, 1);
  await saveDB();
  ok(res, removed);
}));

// ── Leaves ─────────────────────────────────────────────────────────────────
app.get('/api/leaves', wrap(async (req, res) => {
  const { employeeId, year } = req.query;
  let records = db.leaves;
  if (employeeId) records = records.filter((l) => l.employeeId === employeeId);
  if (year) records = records.filter((l) => l.startDate.startsWith(year) || l.endDate.startsWith(year));
  ok(res, records);
}));

function computeDays(startDate, endDate, override) {
  if (override !== undefined && override !== null && override !== '') return Number(override);
  return differenceInCalendarDays(parseISO(endDate), parseISO(startDate)) + 1;
}

app.post('/api/leaves', wrap(async (req, res) => {
  const { employeeId, startDate, endDate, leaveType, days, notes = '', status = 'approved' } = req.body;
  if (!employeeId || !startDate || !endDate || !leaveType) return fail(res, 'employeeId, startDate, endDate and leaveType are required');
  const entry = {
    id: uuid(), employeeId, startDate, endDate, leaveType,
    days: computeDays(startDate, endDate, days), notes, status, createdAt: new Date().toISOString(),
  };
  db.leaves.push(entry);
  await saveDB();
  ok(res, entry);
}));

app.put('/api/leaves/:id', wrap(async (req, res) => {
  const lv = db.leaves.find((l) => l.id === req.params.id);
  if (!lv) return fail(res, 'Leave entry not found', 404);
  const { employeeId, startDate, endDate, leaveType, days, notes, status } = req.body;
  if (employeeId !== undefined) lv.employeeId = employeeId;
  if (startDate !== undefined) lv.startDate = startDate;
  if (endDate !== undefined) lv.endDate = endDate;
  if (leaveType !== undefined) lv.leaveType = leaveType;
  if (notes !== undefined) lv.notes = notes;
  if (status !== undefined) lv.status = status;
  lv.days = computeDays(lv.startDate, lv.endDate, days !== undefined ? days : lv.days);
  await saveDB();
  ok(res, lv);
}));

app.delete('/api/leaves/:id', wrap(async (req, res) => {
  const i = db.leaves.findIndex((l) => l.id === req.params.id);
  if (i === -1) return fail(res, 'Leave entry not found', 404);
  const [removed] = db.leaves.splice(i, 1);
  await saveDB();
  ok(res, removed);
}));

// ── Payments ───────────────────────────────────────────────────────────────
app.get('/api/payments', wrap(async (req, res) => {
  const { employeeId, month } = req.query;
  let records = db.payments;
  if (employeeId) records = records.filter((p) => p.employeeId === employeeId);
  if (month) records = records.filter((p) => (p.paidDate || '').startsWith(month));
  ok(res, records);
}));

app.post('/api/payments', wrap(async (req, res) => {
  const b = req.body;
  if (!b.employeeId || !b.workMonth || !b.paidDate) return fail(res, 'employeeId, workMonth and paidDate are required');
  const dup = db.payments.find((p) => p.employeeId === b.employeeId && p.workMonth === b.workMonth);
  if (dup) return fail(res, `A payment for ${b.workMonth} is already recorded for this employee — edit that record instead.`, 409);
  const netSalary = Number(b.netSalary ?? 0);
  const amountPaid = Number(b.amountPaid ?? 0);
  const partial = amountPaid < netSalary;
  const balance = Math.max(0, netSalary - amountPaid);
  const payment = {
    id: uuid(), employeeId: b.employeeId, workMonth: b.workMonth, paidDate: b.paidDate,
    basicSalary: Number(b.basicSalary ?? 0), leaveDays: Number(b.leaveDays ?? 0),
    deductions: Number(b.deductions ?? 0), phoneRecharge: Number(b.phoneRecharge ?? 0),
    grossSalary: Number(b.grossSalary ?? b.basicSalary ?? 0), netSalary,
    amountPaid, balance,
    dueDate: partial ? format(addDays(parseISO(b.paidDate), 3), 'yyyy-MM-dd') : null,
    paymentType: partial ? 'partial' : 'full', notes: b.notes || '',
    createdAt: new Date().toISOString(),
  };
  db.payments.push(payment);
  await saveDB();
  ok(res, payment);
}));

app.put('/api/payments/:id', wrap(async (req, res) => {
  const p = db.payments.find((x) => x.id === req.params.id);
  if (!p) return fail(res, 'Payment not found', 404);
  const fields = ['workMonth', 'paidDate', 'basicSalary', 'leaveDays', 'deductions', 'phoneRecharge', 'grossSalary', 'netSalary', 'amountPaid', 'notes'];
  for (const f of fields) if (req.body[f] !== undefined) p[f] = req.body[f];
  const partial = Number(p.amountPaid) < Number(p.netSalary);
  p.balance = Math.max(0, Number(p.netSalary) - Number(p.amountPaid));
  p.paymentType = partial ? 'partial' : 'full';
  if (partial && !p.dueDate) p.dueDate = format(addDays(parseISO(p.paidDate), 3), 'yyyy-MM-dd');
  if (!partial) p.dueDate = null;
  await saveDB();
  ok(res, p);
}));

app.delete('/api/payments/:id', wrap(async (req, res) => {
  const i = db.payments.findIndex((x) => x.id === req.params.id);
  if (i === -1) return fail(res, 'Payment not found', 404);
  const [removed] = db.payments.splice(i, 1);
  await saveDB();
  ok(res, removed);
}));

// ── Reports ────────────────────────────────────────────────────────────────
app.get('/api/reports/monthly', wrap(async (req, res) => {
  const month = req.query.month || format(new Date(), 'yyyy-MM');
  const days = eachDayOfInterval({ start: parseISO(`${month}-01`), end: endOfMonth(parseISO(`${month}-01`)) })
    .map((d) => format(d, 'yyyy-MM-dd'));
  const idx = attIndex();
  const employees = db.employees.map((emp) => {
    const grid = {};
    const summary = { present: 0, half_day: 0, on_leave: 0, absent: 0, weekly_off: 0, holiday: 0, unmarked: 0 };
    for (const d of days) {
      const eff = effectiveStatus(emp, d, idx);
      grid[d] = { status: eff.status, shift: eff.shift || null, leaveType: eff.leaveType || null };
      if (summary[eff.status] !== undefined) summary[eff.status]++;
    }
    return { employeeId: emp.id, name: emp.name, role: emp.role, grid, summary };
  });
  ok(res, { month, days, employees });
}));

app.get('/api/reports/salary', wrap(async (req, res) => {
  const month = req.query.month || format(new Date(), 'yyyy-MM');
  const idx = attIndex();
  const rows = db.employees.map((emp) => {
    const existing = db.payments.find((p) => p.employeeId === emp.id && p.workMonth === workMonthLabel(month));
    return { ...computeSalary(emp, month, existing?.phoneRecharge || 0, idx), payment: existing || null, expectedPayday: expectedPayday(month) };
  });
  ok(res, { month, workMonth: workMonthLabel(month), expectedPayday: expectedPayday(month), rows });
}));

app.get('/api/reports/leaves', wrap(async (req, res) => {
  const year = req.query.year || String(new Date().getFullYear());
  const codes = LEAVE_TYPES.map((t) => t.code);
  const employees = db.employees.map((emp) => {
    const byType = Object.fromEntries(codes.map((c) => [c, 0]));
    let total = 0;
    for (const lv of db.leaves) {
      if (lv.employeeId !== emp.id) continue;
      if (!(lv.startDate.startsWith(year) || lv.endDate.startsWith(year))) continue;
      byType[lv.leaveType] = (byType[lv.leaveType] || 0) + lv.days;
      total += lv.days;
    }
    return { employeeId: emp.id, name: emp.name, byType, total };
  });
  ok(res, { year, leaveTypes: LEAVE_TYPES, employees });
}));

// "2026-05" → "May 2026"
function workMonthLabel(monthStr) {
  return format(parseISO(`${monthStr}-01`), 'MMMM yyyy');
}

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
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Urvar HR';

  // Attendance sheet
  const ws = wb.addWorksheet(`Attendance ${format(parseISO(`${month}-01`), 'MMM yyyy')}`);
  const header = ['Employee', ...days.map((d) => format(d, 'd'))];
  ws.addRow(header);
  ws.getRow(1).font = { bold: true };
  ws.getColumn(1).width = 20;
  const idx = attIndex();
  db.employees.forEach((emp) => {
    const effs = days.map((d) => effectiveStatus(emp, format(d, 'yyyy-MM-dd'), idx));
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
  db.employees.forEach((emp) => {
    const s = computeSalary(emp, month, 0, idx);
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
  let records = db.holidays;
  if (year) records = records.filter((h) => h.date.startsWith(year));
  ok(res, records.slice().sort((a, b) => a.date.localeCompare(b.date)));
}));

app.post('/api/holidays', wrap(async (req, res) => {
  const { date, name } = req.body;
  if (!date || !name) return fail(res, 'date and name are required');
  const h = { id: uuid(), date, name };
  db.holidays.push(h);
  await saveDB();
  ok(res, h);
}));

app.delete('/api/holidays/:id', wrap(async (req, res) => {
  const i = db.holidays.findIndex((h) => h.id === req.params.id);
  if (i === -1) return fail(res, 'Holiday not found', 404);
  const [removed] = db.holidays.splice(i, 1);
  await saveDB();
  ok(res, removed);
}));

// ── Settings ───────────────────────────────────────────────────────────────
app.get('/api/settings', wrap(async (req, res) => ok(res, db.settings)));

app.put('/api/settings', wrap(async (req, res) => {
  const { shifts, company } = req.body;
  if (shifts) db.settings.shifts = { ...db.settings.shifts, ...shifts };
  if (company) db.settings.company = { ...db.settings.company, ...company };
  await saveDB();
  ok(res, db.settings);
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

await loadDB();
app.listen(PORT, () => {
  log(`🌿 Urvar HR running at http://localhost:${PORT}`);
  log(`   On your phone (same Wi-Fi): http://${lanAddress()}:${PORT}`);
});
