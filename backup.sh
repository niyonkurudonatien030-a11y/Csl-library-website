#!/bin/sh
# Daily backup of the database. Add to cron:  0 2 * * * /opt/library/deploy/backup.sh
# Works with the plain-file install. With Docker use: docker compose exec library node -e "..." or copy the volume.
set -e
DB="${DB_FILE:-/opt/library/data/library.db}"
OUT="${BACKUP_DIR:-/var/backups/library}"
mkdir -p "$OUT"
sqlite3 "$DB" ".backup '$OUT/library-$(date +%F).db'"
find "$OUT" -name 'library-*.db' -mtime +30 -delete
