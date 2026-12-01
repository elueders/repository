#!/bin/bash
# Show what's running and the latest progress of the export/upload jobs.
#   bash /scripts/nas_status.sh
cd /scripts
if pgrep -af "pst_import.py|eml_upload.py" | grep -v pgrep; then echo "^ still running"; else echo "Nothing running."; fi
for log in bak_export.log upload.log; do
    if [ -f "$log" ]; then echo; echo "===== last lines of $log ====="; tail -n 25 "$log"; fi
done
