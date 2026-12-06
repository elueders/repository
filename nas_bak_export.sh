#!/bin/bash
# Step 1 for the Outlook .bak backups, run inside the mailtools container on the DiskStation:
# merge + dedupe every .bak in "Email Archive" (incl. subfolders) into a reviewable .eml folder,
# keeping only emails that are NOT in the mailbox yet. Runs in the background; progress -> bak_export.log
#
#   bash /scripts/nas_bak_export.sh
set -e
# is_running NAME: is a process with NAME in its command line running? (no pgrep in slim images)
is_running() {
    local f
    for f in /proc/[0-9]*/cmdline; do
        [ "$f" = "/proc/$$/cmdline" ] && continue
        tr '\0' ' ' < "$f" 2>/dev/null | grep -q -- "$1" && return 0
    done
    return 1
}
USER_EMAIL="erik@lueders.us"
SOURCE="/data/Shared/Email Archive"
EXPORT="/data/Shared/Email Archive Merged BAK"
LOG="/scripts/bak_export.log"

cd /scripts
python -c "import pypff" 2>/dev/null || pip install -q libpff-python
if is_running "pst_import.py"; then
    echo "An export is already running. Watch it with:  bash /scripts/nas_status.sh"; exit 1
fi
for attempt in 1 2 3; do
    read -rsp "Password for $USER_EMAIL: " IMAP_PASSWORD; echo
    export IMAP_PASSWORD
    if python imap_dedupe.py --user "$USER_EMAIL" --check-login; then break; fi
    if [ "$attempt" = 3 ]; then echo "Login failed 3 times - giving up."; exit 1; fi
    echo "Wrong password? Please try again."
done
nohup python -u pst_import.py --types .bak --user "$USER_EMAIL" --new-only \
    --export "$EXPORT" "$SOURCE" > "$LOG" 2>&1 &
echo "Started. It keeps running if you close this window."
echo "Showing progress now (Ctrl+C stops WATCHING, not the job). Later: bash /scripts/nas_status.sh"
sleep 2
exec tail -n 40 -f "$LOG"
