#!/bin/bash
set -euo pipefail

SRC="/Users/dipankarchanda/Urvar/Attendance Tracker/data/urvar_attendance.json"
BACKUP_DIR="/Users/dipankarchanda/Urvar/Attendance Tracker/backups"
TS=$(date +%Y-%m-%d_%H%M)

mkdir -p "$BACKUP_DIR"
cp "$SRC" "$BACKUP_DIR/urvar_attendance_${TS}.json"

# Keep 30 days of backups.
find "$BACKUP_DIR" -name 'urvar_attendance_*.json' -mtime +30 -delete
