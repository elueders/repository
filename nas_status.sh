#!/bin/bash
# Show what's running and the latest progress of the export/upload jobs.
#   bash /scripts/nas_status.sh
cd /scripts
running=""
for f in /proc/[0-9]*/cmdline; do
    cmd=$(tr '\0' ' ' < "$f" 2>/dev/null)
    case "$cmd" in *pst_import.py*|*eml_upload.py*) running="$running$cmd"$'\n';; esac
done
if [ -n "$running" ]; then printf '%s' "$running" | sed 's/--user [^ ]* //'; echo "^ still running"; else echo "Nothing running."; fi
for log in bak_export.log upload.log; do
    if [ -f "$log" ]; then echo; echo "===== last lines of $log ====="; tail -n 25 "$log"; fi
done
