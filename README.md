# imap_dedupe

Find and remove duplicate emails in any IMAP account (Gmail, Outlook, iCloud, Fastmail, your ISP, ...).
Pure Python 3 standard library - nothing to install.

## How duplicates are detected
Within each folder, messages with the same `Message-ID` header **and** the same size are treated as duplicates.
Messages with no `Message-ID` fall back to a fingerprint of Date + From + To + Cc + Subject + size.
The oldest copy (lowest UID) is kept.

## Usage
```bash
# 1. Dry run - reports duplicates, changes nothing
python3 imap_dedupe.py --host imap.example.com --user you@example.com --all-folders -v

# 2. Move duplicates into a "Duplicates" folder (reversible - recommended)
python3 imap_dedupe.py --host imap.example.com --user you@example.com --all-folders --move-to Duplicates

# 3. Once you've checked the Duplicates folder, delete it in your mail client.
#    Or delete directly:
python3 imap_dedupe.py --host imap.example.com --user you@example.com --folder INBOX --delete
```
The password is read from `IMAP_PASSWORD` or prompted for; a mistyped password is asked for again (3 attempts).
`--check-login` only tests that the username and password work. Most big providers need an **app password**
(Gmail, Yahoo, iCloud; Outlook.com may require OAuth and not allow passwords at all).

`--host` defaults to Network Solutions (`netsol-imap-oxcs.hostingplatform.com`, port 993, SSL), so Network Solutions users only need `--user`.

`--match loose` instead treats emails in the same folder as duplicates when sender, recipients, subject and
timestamp (to the minute) match, even if their Message-IDs differ.

Other options: `--folder NAME` (repeatable), `--exclude NAME`, `--ignore-size`, `--starttls`, `--port`, `--timeout`, `--yes`.

## Storage report
`--report` shows the server's storage quota, each folder's size, and any messages marked deleted but not yet removed. It changes nothing.
```bash
python3 imap_dedupe.py --user you@example.com --report
```

## Gmail notes
- Gmail "folders" are labels. `[Gmail]/All Mail`, `Important` and `Starred` are skipped automatically with `--all-folders`.
- Deleting in a label only removes the label; to really trash duplicates use `--move-to "[Gmail]/Trash"`.

## Running on a Synology DiskStation
See [SYNOLOGY.md](SYNOLOGY.md).

## Tests
```bash
python3 -m unittest test_imap_dedupe test_pst_import test_eml_upload test_login test_reconnect
```

# pst_import

Upload the emails in Outlook `.pst` / `.ost` files to your IMAP account. Needs `imap_dedupe.py` in the same folder,
plus the PST reader, installed once with:
```bash
python -m pip install libpff-python
```

- Pass PST/OST files or whole folders (subfolders are searched too). Outlook `.bak` backups (e.g. from ScanPST) are
  included if their content really is a PST; `--types .bak` processes only those.
- Each PST becomes `INBOX/Other/<pst file name>/<its folders>`. With `--name X`, **all** PSTs are merged into one
  tree `INBOX/Other/X/...` and each email is uploaded once, even if it's in several PSTs (the copy in the largest PST wins).
- `--export FOLDER` is the **consolidation** step: it merges all the PSTs and writes each unique email once as an
  `.eml` file in a folder tree mirroring the PST folders (unread emails get `[unread]` in the file name). Review and
  prune it in File Explorer, then upload it with `eml_upload.py`. Runs offline (no `--user` needed).
  Add `--user ... --new-only` to export only emails that aren't in your mailbox yet.
- Only emails are imported. Calendar, meeting invitations/responses, contacts, tasks and notes are skipped, as are Deleted Items, Junk E-mail,
  Outbox, RSS Feeds and Sync Issues (`--include-all` imports those too).
- Original dates, read/unread state and attachments are kept.
- Emails already on the server (same Message-ID, any folder) are skipped, so re-running after an interruption
  just continues where it left off. `--allow-copies` turns this off.
- Preview by default; add `--upload` to import. Failures are listed in `pst_import_errors.txt`.

```bash
python pst_import.py --user you@example.com --name "Email Archive" "D:\Email Archive"   # merge all, preview
python pst_import.py --user you@example.com "C:\Mail\Archive 2019.pst"            # preview
python pst_import.py --user you@example.com --upload "C:\Mail\Archive 2019.pst"   # import
```
Password-protected PSTs need the password removed in Outlook first.

# eml_upload

Uploads a folder tree of `.eml` files (e.g. the consolidated archive from `pst_import.py --export`), recreating its
subfolders under `INBOX/Other/<name>` (or, with `--into-mailbox`, back into your existing folders: Inbox → INBOX,
Sent Items → Sent, subfolders matched by name). Skips emails already on the server, uses each email's own date, and keeps
`[unread]` files unread. Preview by default; `--upload` to import. Needs `imap_dedupe.py` and `pst_import.py`
alongside it.

```bash
# 1. consolidate + dedupe all PSTs (offline)
python pst_import.py --export "D:\Merged Email" "D:\Email Archive"
# 2. review D:\Merged Email, delete what you don't want
# 3. preview, then upload
python eml_upload.py --user you@example.com --name "Email Archive" "D:\Merged Email"
python eml_upload.py --user you@example.com --name "Email Archive" --upload "D:\Merged Email"
```
