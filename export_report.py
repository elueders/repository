#!/usr/bin/env python3
"""
export_report.py - check a consolidated archive (from pst_import.py --export) before uploading it.

Shows:
  1. why emails failed, grouped by error (from pst_import_errors.txt)
  2. per folder: how many emails got a made-up Message-ID because the original had none
  3. likely hidden duplicates: emails with the same date, sender, recipients and subject but a
     different Message-ID (e.g. the same sent email saved by two different programs)

It only reads; nothing is changed. Works on Windows and on the DiskStation.

Examples
--------
  python export_report.py "\\\\Diskstation\\Shared\\Email Archive Merged"
  python export_report.py --errors pst_import_errors.txt "\\\\Diskstation\\Shared\\Email Archive Merged"
"""

import argparse
import datetime
import email.header
import email.parser
import email.policy
import email.utils
import os
import re
import sys
from collections import Counter, defaultdict

GENERATED_PREFIX = "<pst-import."


def read_headers(path, limit=65536):
    """Parse just the header block of an .eml file."""
    with open(path, "rb") as fh:
        head = fh.read(limit)
    end = head.find(b"\r\n\r\n")
    if end == -1:
        end = head.find(b"\n\n")
    if end != -1:
        head = head[:end + 2]
    return email.parser.BytesHeaderParser(policy=email.policy.compat32).parsebytes(head)


def _clean(value):
    return " ".join(str(value or "").split()).lower()


def _subject(value):
    try:
        s = _clean(str(email.header.make_header(email.header.decode_header(str(value or "")))))
    except Exception:
        s = _clean(value)
    return s


def _addresses(*values):
    return tuple(sorted({a.lower() for _, a in email.utils.getaddresses([str(v) for v in values if v]) if a}))


def fingerprint(h):
    """Identity of an email independent of its Message-ID, or None if too little to go on."""
    try:
        dt = email.utils.parsedate_to_datetime(h.get("Date")) if h.get("Date") else None
    except (TypeError, ValueError, IndexError):
        dt = None
    if dt is None:
        return None
    if dt.tzinfo is not None:
        dt = dt.astimezone(datetime.timezone.utc)
    sender = _addresses(h.get("From"))
    rcpts = _addresses(h.get("To"), h.get("Cc"))
    if not sender and not rcpts:
        return None
    return (dt.strftime("%Y-%m-%d %H:%M"), sender, rcpts, _subject(h.get("Subject")))


def summarize_errors(path, top=15):
    with open(path, encoding="utf-8", errors="replace") as fh:
        lines = [l.rstrip("\n") for l in fh if l.strip()]
    kinds = Counter()
    for line in lines:
        reason = line.split(" | ")[-1]
        reason = re.sub(r"\d+", "#", reason)[:110]  # group "item 12"/"item 13" etc. together
        kinds[reason] += 1
    print("1. Failures in %s: %d" % (path, len(lines)))
    for reason, n in kinds.most_common(top):
        print("   %6d  %s" % (n, reason))
    if len(kinds) > top:
        print("   ... and %d other kinds" % (len(kinds) - top))
    print()


def main(argv=None):
    p = argparse.ArgumentParser(description="Check a consolidated .eml archive before uploading.",
                                formatter_class=argparse.RawDescriptionHelpFormatter,
                                epilog=__doc__.split("Examples", 1)[1])
    p.add_argument("folder", help="the export folder")
    p.add_argument("--errors", default="pst_import_errors.txt",
                   help="pst_import error log (default: pst_import_errors.txt in the current folder)")
    p.add_argument("--examples", type=int, default=5, help="how many duplicate examples to show (default 5)")
    args = p.parse_args(argv)

    if os.path.isfile(args.errors):
        summarize_errors(args.errors)
    else:
        print("1. No error log found at %s (skipped)\n" % os.path.abspath(args.errors))

    root = os.path.abspath(args.folder)
    if not os.path.isdir(root):
        sys.exit("Folder not found: %s" % args.folder)
    print("Reading email headers in %s (this can take a few minutes) ..." % root)
    per_folder = defaultdict(lambda: [0, 0])   # folder -> [emails, made-up ids]
    groups = defaultdict(list)                 # fingerprint -> [(folder, file, message-id)]
    done = 0
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames.sort()
        rel = os.path.relpath(dirpath, root)
        folder = "(top)" if rel == "." else rel.replace(os.sep, "/")
        for fn in sorted(filenames):
            if not fn.lower().endswith(".eml"):
                continue
            try:
                h = read_headers(os.path.join(dirpath, fn))
            except OSError:
                continue
            msgid = _clean(h.get("Message-ID"))
            per_folder[folder][0] += 1
            if msgid.startswith(GENERATED_PREFIX):
                per_folder[folder][1] += 1
            fp = fingerprint(h)
            if fp:
                groups[fp].append((folder, fn, msgid))
            done += 1
            if done % 5000 == 0:
                print("   ... %d emails read" % done)

    dup_groups = [g for g in groups.values() if len({m for _, _, m in g}) > 1]
    extra = Counter()
    pairs = Counter()
    for g in dup_groups:
        for folder, _, _ in g[1:]:
            extra[folder] += 1
        pairs[" + ".join(sorted({f for f, _, _ in g}))] += len(g) - 1

    print("\n2./3. Per folder")
    print("   %-45s %8s %14s %18s" % ("Folder", "emails", "made-up IDs", "likely duplicates"))
    tot = [0, 0, 0]
    for folder in sorted(per_folder):
        n, gen = per_folder[folder]
        tot = [tot[0] + n, tot[1] + gen, tot[2] + extra[folder]]
        print("   %-45s %8d %14d %18d" % (folder, n, gen, extra[folder]))
    print("   %-45s %8d %14d %18d" % ("TOTAL", tot[0], tot[1], tot[2]))

    print("\n   'likely duplicates' = same date (to the minute), sender, recipients and subject as another")
    print("   email in the archive, but a different Message-ID. %d emails could be removed that way." % tot[2])
    if pairs:
        print("\n   Where they are (folders involved -> extra copies):")
        for where, n in pairs.most_common(10):
            print("   %6d  %s" % (n, where))
    if dup_groups and args.examples:
        print("\n   Examples:")
        for g in dup_groups[:args.examples]:
            for folder, fn, msgid in g:
                print("      %s/%s" % (folder, fn))
            print()
    return 0


if __name__ == "__main__":
    sys.exit(main())
