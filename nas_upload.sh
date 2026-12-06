#!/bin/bash
# Steps 3 + 4, run inside the mailtools container on the DiskStation.
#
#   bash /scripts/nas_upload.sh            preview: what would be uploaded (changes nothing)
#   bash /scripts/nas_upload.sh upload     upload in the background; progress -> upload.log
#
# Uploads "Email Archive Merged BAK" by default; to upload another folder, give it as 2nd argument:
#   bash /scripts/nas_upload.sh preview "/data/Shared/Email Archive Merged"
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
NAME="Email Archive"
MODE="${1:-preview}"
FOLDER="${2:-/data/Shared/Email Archive Merged BAK}"
LOG="/scripts/upload.log"

cd /scripts
if [ ! -d "$FOLDER" ]; then echo "Folder not found: $FOLDER"; exit 1; fi
for attempt in 1 2 3; do
    read -rsp "Password for $USER_EMAIL: " IMAP_PASSWORD; echo
    export IMAP_PASSWORD
    if python imap_dedupe.py --user "$USER_EMAIL" --check-login; then break; fi
    if [ "$attempt" = 3 ]; then echo "Login failed 3 times - giving up."; exit 1; fi
    echo "Wrong password? Please try again."
done
if [ "$MODE" = "upload" ]; then
    if is_running "eml_upload.py"; then
        echo "An upload is already running. Watch it with:  bash /scripts/nas_status.sh"; exit 1
    fi
    nohup python -u eml_upload.py --user "$USER_EMAIL" --name "$NAME" --upload --yes "$FOLDER" > "$LOG" 2>&1 &
    echo "Upload started. It keeps running if you close this window."
    echo "Showing progress now (Ctrl+C stops WATCHING, not the upload). Later: bash /scripts/nas_status.sh"
    sleep 2
    exec tail -n 40 -f "$LOG"
else
    python -u eml_upload.py --user "$USER_EMAIL" --name "$NAME" "$FOLDER"
fi
