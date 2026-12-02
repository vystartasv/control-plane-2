#!/bin/sh
set -eu
: "${RESTIC_REPOSITORY:?Set BACKUP_REPOSITORY to an initialized off-host restic repository}"

trap 'exit 0' TERM INT
while :; do
    umask 077
    if PGPASSWORD="$(cat /run/secrets/postgres_password)" pg_dump --format=custom --file=/backup/m365.dump \
        && restic backup --tag m365 /backup/m365.dump /data/sppkg_store; then
        rm -f /backup/m365.dump
        sleep 86400 &
    else
        rm -f /backup/m365.dump
        printf '%s\n' 'Backup failed. Retrying in one hour.' >&2
        sleep 3600 &
    fi
    wait "$!"
done
