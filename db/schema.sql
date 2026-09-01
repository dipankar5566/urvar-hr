-- Urvar HR schema. Apply with: psql "$DATABASE_URL" -f db/schema.sql
-- Requires Postgres >= 13 (gen_random_uuid() is built into core, no extension needed).

CREATE SEQUENCE IF NOT EXISTS employee_id_seq;

CREATE TABLE IF NOT EXISTS employees (
  id            TEXT PRIMARY KEY,               -- 'EMP001' style, app-generated via employee_id_seq
  name          TEXT NOT NULL,
  role          TEXT NOT NULL DEFAULT '',
  weekly_off    TEXT,                            -- weekday name or NULL
  basic_salary  NUMERIC(12,2) NOT NULL DEFAULT 0,
  phone         TEXT NOT NULL DEFAULT '',
  join_date     DATE NOT NULL,
  address       TEXT NOT NULL DEFAULT '',        -- contract/payslip fields, added for
  pan           TEXT NOT NULL DEFAULT '',        -- employment-contract generation. Owner
  aadhaar       TEXT NOT NULL DEFAULT '',        -- explicitly chose to store full Aadhaar
  bank_account  TEXT NOT NULL DEFAULT '',        -- numbers despite the Aadhaar Act's storage
  bank_ifsc     TEXT NOT NULL DEFAULT ''         -- restrictions on private entities.
);

-- No migration framework in this repo — schema.sql is applied directly and repeatedly
-- (psql -f db/schema.sql). These ADD COLUMN IF NOT EXISTS statements are no-ops on a fresh
-- install (the CREATE TABLE above already has the columns) but are what actually mutate an
-- existing live database when schema.sql is re-run.
ALTER TABLE employees ADD COLUMN IF NOT EXISTS address      TEXT NOT NULL DEFAULT '';
ALTER TABLE employees ADD COLUMN IF NOT EXISTS pan          TEXT NOT NULL DEFAULT '';
ALTER TABLE employees ADD COLUMN IF NOT EXISTS aadhaar      TEXT NOT NULL DEFAULT '';
ALTER TABLE employees ADD COLUMN IF NOT EXISTS bank_account TEXT NOT NULL DEFAULT '';
ALTER TABLE employees ADD COLUMN IF NOT EXISTS bank_ifsc    TEXT NOT NULL DEFAULT '';

CREATE TABLE IF NOT EXISTS attendance (
  id           UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  employee_id  TEXT NOT NULL REFERENCES employees(id) ON DELETE RESTRICT,
  date         DATE NOT NULL,
  status       TEXT NOT NULL CHECK (status IN ('present','half_day','absent','on_leave')),
  shift        TEXT CHECK (shift IN ('morning','afternoon','full')),
  leave_type   TEXT,
  notes        TEXT NOT NULL DEFAULT '',
  marked_at    TIMESTAMPTZ NOT NULL DEFAULT now(),
  marked_by    TEXT NOT NULL DEFAULT 'admin',
  UNIQUE (employee_id, date)
);
CREATE INDEX IF NOT EXISTS idx_attendance_employee_date ON attendance(employee_id, date);
CREATE INDEX IF NOT EXISTS idx_attendance_date ON attendance(date);

CREATE TABLE IF NOT EXISTS leaves (
  id           UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  employee_id  TEXT NOT NULL REFERENCES employees(id) ON DELETE RESTRICT,
  start_date   DATE NOT NULL,
  end_date     DATE NOT NULL,
  leave_type   TEXT NOT NULL,
  days         NUMERIC(5,2) NOT NULL,             -- raw, user-editable, NOT computed
  notes        TEXT NOT NULL DEFAULT '',
  status       TEXT NOT NULL DEFAULT 'approved',
  created_at   TIMESTAMPTZ NOT NULL DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_leaves_employee ON leaves(employee_id);
CREATE INDEX IF NOT EXISTS idx_leaves_daterange ON leaves(start_date, end_date);

CREATE TABLE IF NOT EXISTS payments (
  id             UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  employee_id    TEXT NOT NULL REFERENCES employees(id) ON DELETE RESTRICT,
  work_month     TEXT NOT NULL,                   -- 'March 2026' label, NOT ISO
  paid_date      DATE NOT NULL,
  basic_salary   NUMERIC(12,2) NOT NULL DEFAULT 0,
  leave_days     NUMERIC(5,2) NOT NULL DEFAULT 0,
  deductions     NUMERIC(12,2) NOT NULL DEFAULT 0,
  phone_recharge NUMERIC(12,2) NOT NULL DEFAULT 0,
  gross_salary   NUMERIC(12,2) NOT NULL DEFAULT 0,
  net_salary     NUMERIC(12,2) NOT NULL DEFAULT 0,
  amount_paid    NUMERIC(12,2) NOT NULL DEFAULT 0,
  balance        NUMERIC(12,2) NOT NULL DEFAULT 0,
  due_date       DATE,
  payment_type   TEXT NOT NULL CHECK (payment_type IN ('full','partial')),
  notes          TEXT NOT NULL DEFAULT '',
  created_at     TIMESTAMPTZ NOT NULL DEFAULT now(),
  UNIQUE (employee_id, work_month)
);

CREATE TABLE IF NOT EXISTS holidays (
  id    UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  date  DATE NOT NULL,
  name  TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_holidays_date ON holidays(date);

-- Singleton row: company/shifts config. leaveTypes is intentionally NOT stored here —
-- it stays a hardcoded JS constant in server.js (LEAVE_TYPES), reference data only.
CREATE TABLE IF NOT EXISTS settings (
  id       BOOLEAN PRIMARY KEY DEFAULT TRUE CHECK (id),
  company  JSONB NOT NULL,
  shifts   JSONB NOT NULL
);
