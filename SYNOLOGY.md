# Running the mail scripts on a Synology DiskStation

Running the scripts on the DiskStation reads the PST/.bak files from its own disks (no network in between),
and your PC doesn't need to stay on. Works on Intel/AMD "Plus" models (e.g. RS1219+) with DSM 7.2+.

The examples assume:

| On your PC (Windows)                     | On the DiskStation           | Inside the container |
|------------------------------------------|------------------------------|----------------------|
| `\\Diskstation\Media\Video\Download`     | `/volume2/Media/Video/Download` | `/scripts`        |
| `\\Diskstation\Shared`                   | `/volume2/Shared`            | `/data/Shared`       |

If your shared folders are on another volume, check in **File Station → right-click the folder → Properties →
Location** and change `volume2` below.

## One-time setup

1. **Install Container Manager:** DSM → **Package Center** → search *Container Manager* → Install.
2. **Make a project folder:** in **File Station**, create a folder `mailtools` inside the `docker` shared folder
   (Container Manager creates `docker` when installed).
3. **Create the container:** Container Manager → **Project** → **Create**
   - Project name: `mailtools`
   - Path: `/docker/mailtools`
   - Source: *Create docker-compose.yml*, paste:
     ```yaml
     services:
       mailtools:
         image: python:3.12-slim
         container_name: mailtools
         command: sleep infinity
         restart: unless-stopped
         volumes:
           - /volume2/Shared:/data/Shared
           - /volume2/Media/Video/Download:/scripts
     ```
   - Next → Next → **Done**. It downloads Python and starts the container.
4. **Open a terminal in it:** Container Manager → **Container** → `mailtools` → **Details** (or Action → Open
   terminal) → **Terminal** tab → **Create** → **Launch with command** → `bash`.
5. **Install the PST reader** (in that terminal):
   ```bash
   pip install libpff-python
   ```
   This survives restarts of the container, but not deleting/rebuilding the project; then just run it again.

Put `imap_dedupe.py`, `pst_import.py` and `eml_upload.py` in `\\Diskstation\Media\Video\Download` (= `/scripts`).

## Running a long job

The DSM terminal window may close or time out, so start long jobs in the background with `nohup` and watch the
log. `python -u` makes progress show up in the log immediately.

```bash
cd /scripts

# Consolidate only the Outlook .bak backups, keeping just emails that aren't in the mailbox yet
read -rsp "Mail password: " IMAP_PASSWORD; echo; export IMAP_PASSWORD
nohup python -u pst_import.py --types .bak --user erik@lueders.us --new-only \
    --export "/data/Shared/Email Archive Merged BAK" "/data/Shared/Email Archive" > bak_export.log 2>&1 &

tail -f bak_export.log        # watch progress; Ctrl+C stops watching, NOT the job
```

Check on it later (new terminal): `tail -n 30 /scripts/bak_export.log`. Is it still running? `bash /scripts/nas_status.sh`.
The log is also visible from Windows as `\\Diskstation\Media\Video\Download\bak_export.log`.

### Upload from the DiskStation

```bash
cd /scripts
# preview
python -u eml_upload.py --user erik@lueders.us --name "Email Archive" "/data/Shared/Email Archive Merged BAK"

# upload in the background (the password is read from IMAP_PASSWORD - set it as above in this terminal first)
nohup python -u eml_upload.py --user erik@lueders.us --name "Email Archive" --upload --yes \
    "/data/Shared/Email Archive Merged BAK" > bak_upload.log 2>&1 &
tail -f bak_upload.log
```

`IMAP_PASSWORD` only lives in that terminal session; it isn't saved anywhere.

## Removing it later

Container Manager → **Project** → `mailtools` → **Action → Stop**, then **Delete**. Your files on the shares are
untouched.

## Shortcut scripts (no long commands to type)

`nas_bak_export.sh`, `nas_upload.sh` and `nas_status.sh` wrap the commands above. Put them in
`\\Diskstation\Media\Video\Download` with the `.py` files, then in the container terminal type:

```bash
bash /scripts/nas_bak_export.sh          # step 1: consolidate the .bak files (asks for your mail password)
bash /scripts/nas_status.sh              # is it still running? latest progress
bash /scripts/nas_upload.sh              # step 3: preview the upload
bash /scripts/nas_upload.sh upload       # step 4: upload (in the background)
```

If one of them fails with `$'\r': command not found`, the file got Windows line endings while being saved; fix it
with `sed -i 's/\r$//' /scripts/*.sh` and run it again.
