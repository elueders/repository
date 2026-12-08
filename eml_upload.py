#!/usr/bin/env python3
"""
eml_upload.py - upload a folder tree of .eml files to an IMAP account.

Meant for the consolidated archive written by `pst_import.py --export`, but it
works with any folder of .eml files. Subfolders are recreated on the server:
    <export folder>/Inbox/Clients/x.eml  ->  INBOX/Other/<name>/Inbox/Clients
(change with --target and --name).

- Emails already on the server (same Message-ID, any folder) are skipped, so an
  interrupted upload can simply be run again.
- The email's own Date is used as its received date.
- Files whose name contains "[unread]" are uploaded as unread; all others as read.

SAFE BY DEFAULT: without --upload it only previews what it would do.

Needs imap_dedupe.py and pst_import.py in the same folder (no extra installs).

Examples
--------
  # Preview
  python eml_upload.py --user me@example.com --name "Email Archive" "D:\\Merged Email"

  # Upload
  python eml_upload.py --user me@example.com --name "Email Archive" --upload "D:\\Merged Email"

  # Put the emails back into your existing folders (Inbox, Sent, subfolders) instead
  python eml_upload.py --user me@example.com --into-mailbox --upload "D:\\Merged OST"
"""

import argparse
import email.parser
import email.policy
import email.utils
import datetime
import os
import sys

import imap_dedupe as dd
import pst_import as pi


def read_eml(path):
    with open(path, "rb") as fh:
        raw = fh.read()
    hdr = email.parser.BytesHeaderParser(policy=email.policy.compat32).parsebytes(raw)
    msgid = dd._norm(hdr.get("Message-ID"))
    when = None
    try:
        when = email.utils.parsedate_to_datetime(hdr.get("Date")) if hdr.get("Date") else None
    except (TypeError, ValueError, IndexError):
        when = None
    if when is None:
        when = datetime.datetime.fromtimestamp(os.path.getmtime(path), datetime.timezone.utc)
    elif when.tzinfo is None:
        when = when.replace(tzinfo=datetime.timezone.utc)
    if not msgid:
        import hashlib
        msgid = "sha1:" + hashlib.sha1(raw).hexdigest()
    return raw, msgid, when, "[unread]" not in os.path.basename(path)


# Outlook/other names for the special folders, and the IMAP SPECIAL-USE flag of each
SPECIAL = {
    "\\sent": ("sent", "sent items", "sent messages", "sent mail", "gesendete elemente"),
    "\\drafts": ("drafts",),
    "\\trash": ("trash", "deleted items", "deleted messages"),
    "\\junk": ("junk", "junk e-mail", "junk email", "spam"),
}


def mailbox_folder(parts, server_folders, flags, delim):
    """
    Map an exported folder path onto the existing mailbox: "Inbox/..." -> "INBOX/...",
    "Sent Items" -> the server's Sent folder, and otherwise the existing folder with the
    same name (ignoring upper/lower case). Folders that don't exist yet are created.
    """
    if not parts:
        return "INBOX"
    first, rest = parts[0], list(parts[1:])
    low = first.strip().lower()
    if low == "inbox":
        first = "INBOX"
    else:
        for flag, names in SPECIAL.items():
            if low in names:
                flagged = sorted(n for n, f in flags.items() if flag in f and delim not in n)
                same = sorted(n for n in server_folders if n.lower() in names and delim not in n)
                if flagged or same:
                    first = (flagged or same)[0]
                    break
    encoded = [first if first == "INBOX" or first in server_folders else pi.imap_utf7(first)]
    encoded += [pi.imap_utf7(p.replace(delim, "-").strip() or "Unnamed") for p in rest]
    path = delim.join(encoded)
    by_lower = {n.lower(): n for n in server_folders}
    return by_lower.get(path.lower(), path)


def scan(root):
    """Yield (relative_folder_parts, [eml paths]) for every folder containing .eml files."""
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames.sort()
        emls = sorted(f for f in filenames if f.lower().endswith(".eml"))
        if emls:
            rel = os.path.relpath(dirpath, root)
            parts = () if rel == "." else tuple(rel.split(os.sep))
            yield parts, [os.path.join(dirpath, f) for f in emls]


def main(argv=None):
    p = argparse.ArgumentParser(description="Upload a folder tree of .eml files to IMAP.",
                                formatter_class=argparse.RawDescriptionHelpFormatter,
                                epilog=__doc__.split("Examples", 1)[1])
    p.add_argument("folder", help="folder containing the .eml files (and subfolders)")
    p.add_argument("--host", default="netsol-imap-oxcs.hostingplatform.com", help="IMAP server")
    p.add_argument("--port", type=int, default=None)
    p.add_argument("--starttls", action="store_true")
    p.add_argument("--timeout", type=float, default=30)
    p.add_argument("--user", required=True, help="login / email address")
    p.add_argument("--target", default="INBOX/Other", help="server folder to upload under (default INBOX/Other)")
    p.add_argument("--name", help="folder name on the server (default: the local folder's name)")
    p.add_argument("--into-mailbox", action="store_true",
                   help="put emails into your existing folders (Inbox -> INBOX, Sent Items -> Sent, "
                        "subfolders by name) instead of under --target/--name")
    p.add_argument("--allow-copies", action="store_true",
                   help="upload even if the same email already exists on the server")
    p.add_argument("--upload", action="store_true", help="actually upload (otherwise preview only)")
    p.add_argument("--yes", action="store_true", help="don't ask for confirmation")
    args = p.parse_args(argv)

    root = os.path.abspath(args.folder)
    if not os.path.isdir(root):
        sys.exit("Folder not found: %s" % args.folder)
    name = args.name or os.path.basename(root.rstrip("\\/"))
    folders = list(scan(root))
    if not folders:
        sys.exit("No .eml files found in %s" % root)
    n_files = sum(len(f) for _, f in folders)
    print("Found %d .eml files in %d folders under %s" % (n_files, len(folders), root))

    up = pi.Uploader(args)
    on_server = set()
    if not args.allow_copies:
        print("Checking which emails are already on the server (this can take a few minutes) ...")
        on_server = up.existing_message_ids(sorted(up.folders))
        print("    %d emails on the server" % len(on_server))

    print()
    if args.upload:
        if not args.yes and input("Upload %d emails now? [y/N] " % n_files).strip().lower() not in ("y", "yes"):
            print("Aborted.")
            return 1
        up.ensure_alive()  # the server may have closed the connection while we waited
    else:
        print("PREVIEW - nothing will be uploaded. Add --upload to import.\n")

    errors, summary, seen, done, stop = [], {}, set(), 0, False
    for parts, paths in folders:
        if args.into_mailbox:
            dest = mailbox_folder(parts, up.folders, up.flags, up.delim)
        else:
            dest = pi.dest_folder(args.target, name, parts, up.delim)
        row = summary.setdefault(dest, [0, 0, 0, 0])  # new, already on server/dupe, failed, bytes
        for path in paths:
            try:
                raw, msgid, when, seen_flag = read_eml(path)
            except OSError as exc:
                row[2] += 1
                errors.append("%s | could not read: %s" % (path, exc))
                continue
            if msgid in on_server or msgid in seen:
                row[1] += 1
                continue
            if args.upload:
                up.ensure_folder(dest)
                err = up.append(dest, raw, when, seen_flag)
                if err:
                    row[2] += 1
                    errors.append("%s | %s" % (path, err))
                    if "quota" in err.lower():
                        print("    Server says the mailbox is full - stopping.")
                        stop = True
                        break
                    continue
            seen.add(msgid)
            row[0] += 1
            row[3] += len(raw)
            done += 1
            if args.upload and done % 500 == 0:
                print("    ... %d of %d uploaded" % (done, n_files))
        if stop:
            break

    verb = "uploaded" if args.upload else "to upload"
    print("%-60s %8s %10s %7s %10s" % ("Server folder", verb, "on-server", "failed", "size"))
    tot = [0, 0, 0, 0]
    for dest in sorted(summary):
        row = summary[dest]
        tot = [a + b for a, b in zip(tot, row)]
        print("%-60s %8d %10d %7d %10s" % (dest, row[0], row[1], row[2], pi.human(row[3])))
    print("%-60s %8d %10d %7d %10s" % ("TOTAL", tot[0], tot[1], tot[2], pi.human(tot[3])))
    print("\n%d emails %s (%s); %d skipped because they're already in your mailbox.%s" % (
        tot[0], verb, pi.human(tot[3]), tot[1], " %d failed." % tot[2] if tot[2] else ""))
    if errors:
        log_path = os.path.join(os.getcwd(), "eml_upload_errors.txt")
        with open(log_path, "w", encoding="utf-8") as fh:
            fh.write("\n".join(errors) + "\n")
        print("Details of failures: %s" % log_path)
    try:
        up.conn.logout()
    except Exception:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
