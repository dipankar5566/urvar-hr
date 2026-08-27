// One-time import of data/urvar_attendance.json into Postgres.
// Usage: DATABASE_URL=postgresql://localhost:5432/urvar_hr node scripts/migrate-to-postgres.js
// (or just `npm run migrate` — defaults to the same local connection string as server.js)
//
// Run once, after applying db/schema.sql and before server.js is switched to read Postgres.
// Preserves every existing id (EMP00N and uuid) exactly — never regenerates them.

import { promises as fs } from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import pg from 'pg';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const DATA_FILE = path.join(__dirname, '..', 'data', 'urvar_attendance.json');
const DATABASE_URL = process.env.DATABASE_URL || 'postgresql://localhost:5432/urvar_hr';

async function main() {
  const raw = await fs.readFile(DATA_FILE, 'utf8');
  const db = JSON.parse(raw);

  const pool = new pg.Pool({ connectionString: DATABASE_URL });
  const client = await pool.connect();

  try {
    const { rows: [{ count }] } = await client.query('SELECT count(*) FROM employees');
    if (Number(count) > 0) {
      throw new Error(
        `employees table already has ${count} row(s) — refusing to double-import. ` +
        `If you want to re-run this, truncate the tables first.`
      );
    }
  } catch (e) {
    if (e.code === '42P01') {
      throw new Error('Tables do not exist yet. Run: psql "$DATABASE_URL" -f db/schema.sql first.');
    }
    throw e;
  }

  try {
    await client.query('BEGIN');

    let maxNum = 0;
    const empIds = new Set(db.employees.map((e) => e.id));
    for (const e of db.employees) {
      await client.query(
        `INSERT INTO employees (id, name, role, weekly_off, basic_salary, phone, join_date)
         VALUES ($1,$2,$3,$4,$5,$6,$7)`,
        [e.id, e.name, e.role, e.weeklyOff ?? null, e.basicSalary, e.phone ?? '', e.joinDate]
      );
      const n = parseInt(String(e.id).replace('EMP', ''), 10);
      if (!Number.isNaN(n) && n > maxNum) maxNum = n;
    }

    // Orphaned rows (referencing an employeeId that was later deleted, back when the JSON-file
    // era had no FK/cascade enforcement) can't satisfy the new schema's FK constraint. Skip and
    // report them rather than fail the whole import.
    const skipped = { attendance: [], leaves: [], payments: [] };
    db.attendance = db.attendance.filter((a) => (empIds.has(a.employeeId) ? true : (skipped.attendance.push(a), false)));
    db.leaves = db.leaves.filter((l) => (empIds.has(l.employeeId) ? true : (skipped.leaves.push(l), false)));
    db.payments = db.payments.filter((p) => (empIds.has(p.employeeId) ? true : (skipped.payments.push(p), false)));

    for (const a of db.attendance) {
      await client.query(
        `INSERT INTO attendance (id, employee_id, date, status, shift, leave_type, notes, marked_at, marked_by)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9)`,
        [a.id, a.employeeId, a.date, a.status, a.shift ?? null, a.leaveType ?? null, a.notes ?? '', a.markedAt, a.markedBy ?? 'admin']
      );
    }

    for (const l of db.leaves) {
      await client.query(
        `INSERT INTO leaves (id, employee_id, start_date, end_date, leave_type, days, notes, status, created_at)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9)`,
        [l.id, l.employeeId, l.startDate, l.endDate, l.leaveType, l.days, l.notes ?? '', l.status ?? 'approved', l.createdAt]
      );
    }

    for (const p of db.payments) {
      await client.query(
        `INSERT INTO payments (id, employee_id, work_month, paid_date, basic_salary, leave_days, deductions,
           phone_recharge, gross_salary, net_salary, amount_paid, balance, due_date, payment_type, notes, created_at)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16)`,
        [p.id, p.employeeId, p.workMonth, p.paidDate, p.basicSalary, p.leaveDays, p.deductions,
         p.phoneRecharge, p.grossSalary, p.netSalary, p.amountPaid, p.balance, p.dueDate ?? null, p.paymentType, p.notes ?? '', p.createdAt]
      );
    }

    for (const h of db.holidays) {
      await client.query(
        `INSERT INTO holidays (id, date, name) VALUES ($1,$2,$3)`,
        [h.id, h.date, h.name]
      );
    }

    // leaveTypes intentionally skipped — stays a hardcoded JS constant in server.js.
    await client.query(
      `INSERT INTO settings (id, company, shifts) VALUES (true, $1, $2)`,
      [JSON.stringify(db.settings.company), JSON.stringify(db.settings.shifts)]
    );

    await client.query('SELECT setval($1, $2, true)', ['employee_id_seq', maxNum]);

    const counts = {};
    for (const table of ['employees', 'attendance', 'leaves', 'payments', 'holidays']) {
      const { rows: [{ count }] } = await client.query(`SELECT count(*) FROM ${table}`);
      counts[table] = Number(count);
    }

    const expected = {
      employees: db.employees.length,
      attendance: db.attendance.length,
      leaves: db.leaves.length,
      payments: db.payments.length,
      holidays: db.holidays.length,
    };

    for (const table of Object.keys(expected)) {
      if (counts[table] !== expected[table]) {
        throw new Error(`Row count mismatch on ${table}: expected ${expected[table]}, got ${counts[table]}`);
      }
    }

    await client.query('COMMIT');

    console.log('Migration complete. Row counts:');
    for (const table of Object.keys(expected)) {
      console.log(`  ${table}: ${counts[table]}`);
    }
    console.log(`  settings: 1 (leaveTypes skipped, stays hardcoded in server.js)`);
    console.log(`  employee_id_seq seeded to ${maxNum}`);
    const skippedTotal = skipped.attendance.length + skipped.leaves.length + skipped.payments.length;
    if (skippedTotal) {
      console.log(`\nSkipped ${skippedTotal} orphaned row(s) (employeeId not in employees table):`);
      for (const [table, rows] of Object.entries(skipped)) {
        for (const r of rows) console.log(`  ${table}: ${r.id} (employeeId ${r.employeeId})`);
      }
    }
  } catch (e) {
    await client.query('ROLLBACK');
    throw e;
  } finally {
    client.release();
    await pool.end();
  }
}

main().catch((e) => {
  console.error('Migration failed:', e.message);
  process.exit(1);
});
