# 🌿 Urvar HR — Attendance & Salary Tracker

A local, single-user web app to track daily attendance, leave, and salary payments for a small
staff. Runs locally on Node.js, works from any phone on the same Wi-Fi, and exports Excel
reports. No database, no login — all data lives in one JSON file that survives restarts and is
trivial to back up.

---

## Requirements

- [Node.js](https://nodejs.org) 18 or newer (includes `npm`).

## Install

From this folder, run once:

```bash
npm install
```

## Start

```bash
node server.js
```

You should see:

```
🌿 Urvar HR running at http://localhost:3000
   On your phone (same Wi-Fi): http://<your-mac-ip>:3000
```

## Access

- **On this computer:** open <http://localhost:3000>
- **On your iPhone / other devices (same Wi-Fi):** open `http://<your-mac-ip>:3000`
  (the server prints the exact address on startup).

### Add to iPhone Home Screen

1. Open the site in **Safari** on your iPhone.
2. Tap the **Share** button (square with an up arrow).
3. Scroll down and tap **Add to Home Screen**.
4. Tap **Add**. The app now opens full-screen like a native app.

---

## Where the data lives

All data — employees, attendance, leaves, payments, holidays, settings — is stored in a single
file:

```
data/urvar_attendance.json
```

It is created automatically with seed data the first time you start the server.

## Back up

Just **copy that one file** somewhere safe:

```bash
cp data/urvar_attendance.json ~/urvar-backup-$(date +%Y-%m-%d).json
```

To restore, copy a backup back over `data/urvar_attendance.json` and restart the server.

---

## Notes

- **Weekly off** is per employee, e.g. Employee A & B → Sunday, Employee C → Monday, Employee D →
  none.
- **Salary cycle:** work done in a month is expected to be paid by the **7th of the next
  month** (e.g. April work → paid by 7 May). The app shows reminders/overdue alerts based on
  this but never blocks you from recording a payment on any date.
- **Salary formula:** per-day = basic ÷ 26; LWP days deduct a full day, half-day (HD) deducts
  half; all other leave types are paid (no deduction).
- **Export:** the Reports page exports a real `.xlsx` (Excel) workbook with colored attendance
  cells and a salary breakdown.

---

## License

All rights reserved. See [LICENSE](LICENSE).
