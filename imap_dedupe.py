#!/usr/bin/env python3
"""
imap_dedupe.py - find and remove duplicate emails in an IMAP account.

Duplicates are detected per folder. Two messages count as duplicates when they
share the same Message-ID header (and the same size, unless --ignore-size is
given). Messages without a Message-ID fall back to a fingerprint of
Date + From + To + Cc + Subject + size. The oldest copy (lowest UID) is kept.

SAFE BY DEFAULT: without --move-to or --delete the script only reports what
it would do and changes nothing.

Examples
--------
  # Dry run on the inbox (no changes made)
  python3 imap_dedupe.py --host imap.example.com --user me@example.com

  # Dry run across every folder
  python3 imap_dedupe.py --host imap.example.com --user me@example.com --all-folders

  # Move duplicates into a "Duplicates" folder (reversible - recommended)
  python3 imap_dedupe.py --host imap.example.com --user me@example.com \
      --all-folders --move-to Duplicates

  # Permanently delete duplicates
  python3 imap_dedupe.py --host imap.example.com --user me@example.com \
      --folder INBOX --delete

The password is read from the IMAP_PASSWORD environment variable, or prompted
for. For Gmail / Outlook / iCloud / Yahoo you normally need an "app password".
"""

import argparse
import datetime
import email
import email.header
import email.policy
import email.utils
import getpass
import hashlib
import imaplib
import os
import re
import sys
from collections import OrderedDict

HEADER_FIELDS = "MESSAGE-ID DATE FROM TO CC SUBJECT"
FETCH_BATCH = 500

_LIST_RE = re.compile(r'\((?P<flags>[^)]*)\)\s+(?P<delim>"(?:[^"\\]|\\.)*"|NIL)\s+(?P<name>.+)$')
_UID_RE = re.compile(rb"UID (\d+)")
_SIZE_RE = re.compile(rb"RFC822\.SIZE (\d+)")


# --------------------------------------------------------------------------- helpers

def quote_mailbox(name):
    """Quote a mailbox name for use in an IMAP command."""
    return '"' + name.replace("\\", "\\\\").replace('"', '\\"') + '"'


def parse_list_line(line):
    """Parse one LIST response line -> (flags, name) or None."""
    if isinstance(line, bytes):
        line = line.decode("utf-8", "replace")
    m = _LIST_RE.match(line.strip())
    if not m:
        return None
    flags = m.group("flags").split()
    name = m.group("name").strip()
    if name.startswith('"') and name.endswith('"'):
        name = re.sub(r'\\(.)', r'\1', name[1:-1])
    return flags, name


def _norm(value):
    return " ".join(str(value or "").split()).lower()


def _decoded(value):
    try:
        return _norm(str(email.header.make_header(email.header.decode_header(str(value or "")))))
    except Exception:
        return _norm(value)


def _addresses(*values):
    return tuple(sorted({a.lower() for _, a in email.utils.getaddresses([str(v) for v in values if v]) if a}))


def loose_key(msg):
    """
    Identity that ignores the Message-ID: same timestamp (to the minute, any time zone),
    same sender, same recipients (To + Cc) and same subject. None if there's too little to go on.
    """
    try:
        dt = email.utils.parsedate_to_datetime(msg.get("Date")) if msg.get("Date") else None
    except (TypeError, ValueError, IndexError):
        dt = None
    sender = _addresses(msg.get("From"))
    if dt is None or not sender:
        return None
    if dt.tzinfo is not None:
        dt = dt.astimezone(datetime.timezone.utc)
    rcpts = _addresses(msg.get("To"), msg.get("Cc"))
    return "loose:" + "\x00".join([dt.strftime("%Y-%m-%d %H:%M"), ",".join(sender), ",".join(rcpts),
                                    _decoded(msg.get("Subject"))])


def message_key(header_bytes, size, ignore_size=False, match="id"):
    """Build a duplicate-detection key from raw header bytes and message size."""
    msg = email.message_from_bytes(header_bytes, policy=email.policy.compat32)
    if match == "loose":
        return loose_key(msg)
    msgid = _norm(msg.get("Message-ID"))
    size_part = "" if ignore_size else str(size)
    if msgid:
        return "id:" + msgid + "|" + size_part
    parts = [_norm(msg.get(h)) for h in ("Date", "From", "To", "Cc", "Subject")]
    if not any(parts):
        return None  # nothing to identify it by - never treat as duplicate
    digest = hashlib.sha256("\x00".join(parts + [str(size)]).encode()).hexdigest()
    return "hdr:" + digest


def parse_fetch_response(data):
    """Turn an imaplib FETCH response into a list of (uid, size, header_bytes)."""
    out = []
    for item in data:
        if not isinstance(item, tuple) or len(item) < 2:
            continue
        meta, body = item[0], item[1]
        uid_m = _UID_RE.search(meta)
        size_m = _SIZE_RE.search(meta)
        if not uid_m:
            continue
        out.append((int(uid_m.group(1)), int(size_m.group(1)) if size_m else 0, body or b""))
    return out


def find_duplicates(messages, ignore_size=False, match="id"):
    """
    messages: iterable of (uid, size, header_bytes)
    returns:  list of (kept_uid, [duplicate_uids]) groups
    """
    groups = OrderedDict()
    for uid, size, hdr in sorted(messages, key=lambda m: m[0]):
        key = message_key(hdr, size, ignore_size, match)
        if key is None:
            continue
        groups.setdefault(key, []).append(uid)
    return [(uids[0], uids[1:]) for uids in groups.values() if len(uids) > 1]


def chunks(seq, n):
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


def uid_set(uids):
    return ",".join(str(u) for u in uids)


# --------------------------------------------------------------------------- IMAP work

def check(typ, data, what):
    if typ != "OK":
        raise RuntimeError("%s failed: %r" % (what, data))
    return data


def list_folders(conn):
    data = check(*conn.list(), what="LIST")
    folders = []
    for line in data:
        parsed = parse_list_line(line)
        if not parsed:
            continue
        flags, name = parsed
        if any(f.lower() == "\\noselect" for f in flags):
            continue
        folders.append((flags, name))
    return folders


def fetch_headers(conn):
    data = check(*conn.uid("SEARCH", None, "ALL"), what="UID SEARCH")
    uids = data[0].split() if data and data[0] else []
    messages = []
    for batch in chunks(uids, FETCH_BATCH):
        spec = b",".join(batch).decode()
        resp = check(*conn.uid("FETCH", spec,
                               "(UID RFC822.SIZE BODY.PEEK[HEADER.FIELDS (%s)])" % HEADER_FIELDS),
                     what="UID FETCH")
        messages.extend(parse_fetch_response(resp))
    return messages


def remove_duplicates(conn, uids, move_to, capabilities):
    has_move = "MOVE" in capabilities
    has_uidplus = "UIDPLUS" in capabilities
    for batch in chunks(uids, FETCH_BATCH):
        spec = uid_set(batch)
        if move_to and has_move:
            check(*conn.uid("MOVE", spec, quote_mailbox(move_to)), what="UID MOVE")
            continue
        if move_to:
            check(*conn.uid("COPY", spec, quote_mailbox(move_to)), what="UID COPY")
        check(*conn.uid("STORE", spec, "+FLAGS.SILENT", r"(\Deleted)"), what="UID STORE")
        if has_uidplus:
            check(*conn.uid("EXPUNGE", spec), what="UID EXPUNGE")
    if not has_move and not has_uidplus:
        # Plain EXPUNGE also removes any messages that were already flagged \Deleted.
        check(*conn.expunge(), what="EXPUNGE")


def describe(conn, uid):
    typ, data = conn.uid("FETCH", str(uid), "(BODY.PEEK[HEADER.FIELDS (DATE FROM SUBJECT)])")
    for _, _, hdr in parse_fetch_response(data) if typ == "OK" else []:
        msg = email.message_from_bytes(hdr)
        return "%s | %s | %s" % (msg.get("Date", "?"), msg.get("From", "?"), msg.get("Subject", "(no subject)"))
    return "(could not read headers)"


def process_folder(conn, folder, args, capabilities):
    typ, data = conn.select(quote_mailbox(folder), readonly=not (args.delete or args.move_to))
    if typ != "OK":
        print("  ! could not open %s: %r" % (folder, data))
        return 0
    messages = fetch_headers(conn)
    groups = find_duplicates(messages, args.ignore_size, getattr(args, "match", "id"))
    dupes = sorted(u for _, d in groups for u in d)
    print("%-40s %6d messages, %5d duplicates" % (folder, len(messages), len(dupes)))

    if args.verbose:
        for kept, extra in groups[: args.verbose]:
            print("    keep UID %s, remove %d copies: %s" % (kept, len(extra), describe(conn, kept)))

    if dupes and (args.delete or args.move_to):
        remove_duplicates(conn, dupes, args.move_to, capabilities)
        print("  -> %s %d duplicates" % ("moved to " + args.move_to if args.move_to else "deleted", len(dupes)))
    conn.close()
    return len(dupes)


_FLAGS_RE = re.compile(rb"FLAGS \(([^)]*)\)")
_STORAGE_RE = re.compile(rb"STORAGE (\d+) (\d+)", re.I)


def parse_size_flags(data):
    """FETCH (RFC822.SIZE FLAGS) response -> list of (size, is_deleted)."""
    out = []
    for item in data:
        meta = item[0] if isinstance(item, tuple) else item
        if not isinstance(meta, bytes):
            continue
        size_m = _SIZE_RE.search(meta)
        if not size_m:
            continue
        flags_m = _FLAGS_RE.search(meta)
        deleted = bool(flags_m and b"\\deleted" in flags_m.group(1).lower())
        out.append((int(size_m.group(1)), deleted))
    return out


def human(nbytes):
    for unit in ("B", "KB", "MB", "GB"):
        if nbytes < 1024 or unit == "GB":
            return "%.1f %s" % (nbytes, unit) if unit != "B" else "%d B" % nbytes
        nbytes /= 1024.0


def folder_usage(conn, folder):
    """Return (message_count, total_bytes, deleted_count, deleted_bytes) or None."""
    typ, _ = conn.select(quote_mailbox(folder), readonly=True)
    if typ != "OK":
        return None
    data = check(*conn.uid("SEARCH", None, "ALL"), what="UID SEARCH")
    uids = data[0].split() if data and data[0] else []
    items = []
    for batch in chunks(uids, FETCH_BATCH):
        resp = check(*conn.uid("FETCH", b",".join(batch).decode(), "(RFC822.SIZE FLAGS)"),
                     what="UID FETCH")
        items.extend(parse_size_flags(resp))
    conn.close()
    deleted = [s for s, d in items if d]
    return len(items), sum(s for s, _ in items), len(deleted), sum(deleted)


def report(conn, folders, capabilities):
    if "QUOTA" in capabilities:
        typ, data = conn.getquotaroot("INBOX")
        for line in data if typ == "OK" else []:
            for part in (line if isinstance(line, list) else [line]):
                m = _STORAGE_RE.search(part if isinstance(part, bytes) else b"")
                if m:
                    used, limit = int(m.group(1)) * 1024, int(m.group(2)) * 1024
                    print("Server-reported storage: %s used of %s\n" % (human(used), human(limit)))
    else:
        print("(Server does not report a storage quota over IMAP.)\n")

    print("%-40s %8s %10s   %s" % ("Folder", "Messages", "Size", "Marked deleted, not yet removed"))
    totals = [0, 0, 0, 0]
    rows = []
    for folder in folders:
        usage = folder_usage(conn, folder)
        if usage is None:
            print("%-40s   (could not open)" % folder)
            continue
        rows.append((folder, usage))
        totals = [a + b for a, b in zip(totals, usage)]
    for folder, (n, size, dn, dsize) in sorted(rows, key=lambda r: -r[1][1]):
        print("%-40s %8d %10s   %s" % (folder, n, human(size),
                                       "%d (%s)" % (dn, human(dsize)) if dn else "-"))
    print("%-40s %8d %10s   %s" % ("TOTAL", totals[0], human(totals[1]),
                                   "%d (%s)" % (totals[2], human(totals[3])) if totals[2] else "-"))


def ensure_folder(conn, name):
    typ, _ = conn.select(quote_mailbox(name), readonly=True)
    if typ == "OK":
        conn.close()
        return
    check(*conn.create(quote_mailbox(name)), what="CREATE %s" % name)
    print("Created folder %s" % name)


# --------------------------------------------------------------------------- CLI

def parse_args(argv=None):
    p = argparse.ArgumentParser(description="Find and remove duplicate emails over IMAP.",
                                formatter_class=argparse.RawDescriptionHelpFormatter,
                                epilog=__doc__.split("Examples", 1)[1] if "Examples" in __doc__ else None)
    p.add_argument("--host", default="netsol-imap-oxcs.hostingplatform.com",
                   help="IMAP server (default: Network Solutions, netsol-imap-oxcs.hostingplatform.com)")
    p.add_argument("--port", type=int, default=None, help="default 993 (SSL) or 143 (--starttls)")
    p.add_argument("--user", required=True, help="login / email address")
    p.add_argument("--starttls", action="store_true", help="use STARTTLS on port 143 instead of SSL")
    p.add_argument("--folder", action="append", default=[], help="folder to scan (repeatable, default INBOX)")
    p.add_argument("--all-folders", action="store_true", help="scan every selectable folder")
    p.add_argument("--exclude", action="append", default=[], help="folder to skip (repeatable)")
    p.add_argument("--match", choices=("id", "loose"), default="id",
                   help="id (default): same Message-ID (and size). loose: same sender, recipients, subject "
                        "and timestamp to the minute, even if the Message-IDs differ")
    p.add_argument("--ignore-size", action="store_true",
                   help="match on Message-ID alone, even if message sizes differ")
    action = p.add_mutually_exclusive_group()
    action.add_argument("--move-to", metavar="FOLDER", help="move duplicates to FOLDER (recommended)")
    action.add_argument("--delete", action="store_true", help="permanently delete duplicates")
    p.add_argument("-v", "--verbose", type=int, nargs="?", const=10, default=0, metavar="N",
                   help="show the first N duplicate groups per folder (default 10)")
    p.add_argument("--yes", action="store_true", help="don't ask for confirmation")
    p.add_argument("--check-login", action="store_true",
                   help="only check that the username/password work, then exit")
    p.add_argument("--report", action="store_true",
                   help="only show storage used and the size of each folder (changes nothing)")
    p.add_argument("--timeout", type=float, default=30, help="connection timeout in seconds (default 30)")
    return p.parse_args(argv)


LOGIN_ATTEMPTS = 3


def _open(args, port):
    try:
        if args.starttls:
            conn = imaplib.IMAP4(args.host, port, timeout=args.timeout)
            conn.starttls()
        else:
            conn = imaplib.IMAP4_SSL(args.host, port, timeout=args.timeout)
    except (OSError, imaplib.IMAP4.error) as exc:
        sys.exit("Could not connect to %s:%d (%s).\n"
                 "Check the server name, your internet connection, and that a firewall or\n"
                 "antivirus program isn't blocking outgoing connections on port %d."
                 % (args.host, port, exc, port))
    # Connected: no timeout for the (possibly long) mailbox scan itself.
    conn.sock.settimeout(None)
    return conn


def connect(args, password=None, quiet=False, attempts=LOGIN_ATTEMPTS):
    """
    Connect and log in. The password is remembered on args for reconnects.
    A typed password that is wrong is asked for again (up to `attempts` times);
    a password given via IMAP_PASSWORD (or a remembered one) is not re-asked.
    """
    port = args.port or (143 if args.starttls else 993)
    if not quiet:
        print("Connecting to %s:%d ..." % (args.host, port))
    given = password or getattr(args, "password", None) or os.environ.get("IMAP_PASSWORD")
    for attempt in range(1, attempts + 1):
        conn = _open(args, port)
        pw = given or getpass.getpass("Password for %s: " % args.user)
        try:
            conn.login(args.user, pw)
        except imaplib.IMAP4.error as exc:
            try:
                conn.logout()
            except Exception:
                pass
            if given:
                sys.exit("Login failed for %s: %s\nCheck your username and password." % (args.user, exc))
            if attempt == attempts:
                sys.exit("Login failed %d times for %s - giving up. Check your username and password."
                         % (attempts, args.user))
            print("Login failed - wrong password? Please try again (%d attempt%s left)."
                  % (attempts - attempt, "s" if attempts - attempt > 1 else ""))
            continue
        args.password = pw
        return conn


def main(argv=None):
    args = parse_args(argv)
    conn = connect(args)
    if args.check_login:
        print("Login OK.")
        conn.logout()
        return 0
    try:
        capabilities = {c.decode().upper() if isinstance(c, bytes) else c.upper()
                        for c in conn.capabilities}
        all_folders = list_folders(conn)

        if args.report:
            report(conn, [n for _, n in all_folders], capabilities)
            return 0

        if args.all_folders:
            folders = [n for _, n in all_folders]
        else:
            folders = args.folder or ["INBOX"]
        skip = set(args.exclude)
        if args.move_to:
            skip.add(args.move_to)
        # Gmail's virtual folders contain copies of every message - never dedupe them.
        for flags, name in all_folders:
            if {f.lower() for f in flags} & {"\\all", "\\important", "\\flagged"}:
                if args.all_folders:
                    skip.add(name)
        folders = [f for f in folders if f not in skip]

        if args.delete or args.move_to:
            what = "MOVE duplicates to '%s'" % args.move_to if args.move_to else "PERMANENTLY DELETE duplicates"
            print("This will %s in %d folder(s): %s" % (what, len(folders), ", ".join(folders)))
            if not args.yes and input("Continue? [y/N] ").strip().lower() not in ("y", "yes"):
                print("Aborted.")
                return 1
            if args.move_to:
                ensure_folder(conn, args.move_to)
        else:
            print("DRY RUN - nothing will be changed. Use --move-to FOLDER or --delete to act.\n")

        total = 0
        for folder in folders:
            total += process_folder(conn, folder, args, capabilities)
        print("\nTotal duplicates %s: %d" % (
            "found" if not (args.delete or args.move_to) else "removed", total))
    finally:
        try:
            conn.logout()
        except Exception:
            pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
