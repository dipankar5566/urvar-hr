#!/bin/bash
set -euo pipefail

DB_URL="${DATABASE_URL:-postgresql://localhost:5432/urvar_hr}"
BACKUP_DIR="/Users/dipankarchanda/Urvar/Attendance Tracker/backups"
TS=$(date +%Y-%m-%d_%H%M)
PG_DUMP="/Applications/Postgres.app/Contents/Versions/16/bin/pg_dump"   # absolute path — launchd has no shell PATH

mkdir -p "$BACKUP_DIR"
"$PG_DUMP" "$DB_URL" --format=custom --file="$BACKUP_DIR/urvar_hr_${TS}.dump"

# Keep 30 days of backups. Old urvar_attendance_*.json backups from the pre-Postgres era are
# left untouched — historical archive, not managed by this script anymore.
find "$BACKUP_DIR" -name 'urvar_hr_*.dump' -mtime +30 -delete
