#!/usr/bin/env python3
"""
pst_import.py - upload the emails in Outlook .pst / .ost files to an IMAP account.

Each PST becomes a folder tree on the server, by default:
    INBOX/Other/<pst file name>/<the PST's own folders>
(change with --target and --name). Only emails are imported - calendar items,
contacts, tasks and notes are skipped. Original dates, read/unread state and
attachments are kept.

Emails that are already on the server (same Message-ID, in any folder) are
skipped, so it is safe to run again: an interrupted import just continues.

SAFE BY DEFAULT: without --upload it only previews what it would do.

Needs the PST reader once:    pip install libpff-python
and imap_dedupe.py in the same folder as this script.

Examples
--------
  # Preview (nothing is uploaded)
  python pst_import.py --user me@example.com "C:\\Mail\\Old Archive.pst"

  # Upload two PSTs
  python pst_import.py --user me@example.com --upload archive2019.pst archive2020.pst

  # Put a PST somewhere else, under a different name
  python pst_import.py --user me@example.com --target INBOX/Archive --name 2019 --upload old.pst
"""

import argparse
import base64
import codecs
import datetime
import email.encoders
import email.header
import email.parser
import email.policy
import email.utils
import hashlib
import imaplib
import mimetypes
import os
import re
import sys
import time
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.message import MIMEMessage
from email.charset import Charset, QP

import imap_dedupe as dd

# MAPI property tags
PR_MESSAGE_CLASS = 0x001A
PR_SUBJECT = 0x0037
PR_SENDER_NAME = 0x0C1A
PR_SENDER_EMAIL = 0x0C1F
PR_SENDER_SMTP = 0x5D01
PR_SENT_REPRESENTING_EMAIL = 0x0065
PR_SENT_REPRESENTING_SMTP = 0x5D02
PR_MESSAGE_FLAGS = 0x0E07
PR_INTERNET_MESSAGE_ID = 0x1035
PR_INTERNET_CPID = 0x3FDE
PR_IN_REPLY_TO = 0x1042
PR_RECIPIENT_TYPE = 0x0C15
PR_DISPLAY_NAME = 0x3001
PR_EMAIL_ADDRESS = 0x3003
PR_SMTP_ADDRESS = 0x39FE
PR_ATTACH_METHOD = 0x3705
PR_ATTACH_FILENAME = 0x3704
PR_ATTACH_LONG_FILENAME = 0x3707
PR_ATTACH_MIME_TAG = 0x370E
PR_ATTACH_CONTENT_ID = 0x3712
PR_ATTACHMENT_HIDDEN = 0x7FFE

MSGFLAG_READ = 0x1
ATTACH_EMBEDDED_MSG = 5

MAIL_CLASSES = ("ipm.note", "ipm.schedule.meeting", "report.", "ipm.post")
DEFAULT_SKIP = ["Deleted Items", "Junk E-mail", "Junk Email", "Outbox", "RSS Feeds",
                "Sync Issues", "Conversation Action Settings", "Quick Step Settings"]
DROP_HEADERS = {"content-type", "content-transfer-encoding", "mime-version", "content-disposition"}
CODEPAGES = {65001: "utf-8", 1200: "utf-16-le", 1201: "utf-16-be", 20127: "ascii", 28591: "latin-1",
             50220: "iso2022_jp", 50221: "iso2022_jp", 50222: "iso2022_jp", 51932: "euc_jp",
             936: "gbk", 950: "big5", 949: "cp949", 932: "cp932", 54936: "gb18030"}


# --------------------------------------------------------------------------- MAPI helpers

def props(item, record_set=0):
    """Return {tag: record_entry} for one record set of a pypff item."""
    try:
        rs = item.get_record_set(record_set)
    except Exception:
        return {}
    out = {}
    for i in range(rs.number_of_entries):
        e = rs.get_entry(i)
        out.setdefault(e.entry_type, e)
    return out


def pstr(p, tag):
    e = p.get(tag)
    if e is None:
        return None
    try:
        v = e.data_as_string
    except Exception:
        return None
    return v.strip("\x00").strip() if v else None


def pint(p, tag):
    e = p.get(tag)
    if e is None:
        return None
    try:
        return e.data_as_integer
    except Exception:
        return None


def codec_for(cpid):
    for name in (CODEPAGES.get(cpid), "cp%d" % cpid if cpid else None, "iso-8859-%d" % (cpid - 28590)
                 if cpid and 28591 <= cpid <= 28606 else None):
        if name:
            try:
                codecs.lookup(name)
                return name
            except LookupError:
                pass
    return None


def decode_body(data, cpid):
    if data is None:
        return None
    if isinstance(data, str):
        return data
    for enc in filter(None, ("utf-8", codec_for(cpid), "cp1252")):
        try:
            return data.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", "replace")


def smtp_address(*candidates):
    """First candidate that looks like an internet address (not an Exchange /O=... DN)."""
    for c in candidates:
        if c and "@" in c and not c.upper().startswith("/O="):
            return c
    return None


def recipients(message):
    """-> {"to": [...], "cc": [...], "bcc": [...]} of formatted addresses."""
    out = {"to": [], "cc": [], "bcc": []}
    try:
        r = message.recipients
    except Exception:
        r = None
    if r is None:
        return out
    for i in range(r.number_of_record_sets):
        p = props(r, i)
        name = pstr(p, PR_DISPLAY_NAME)
        addr = smtp_address(pstr(p, PR_SMTP_ADDRESS), pstr(p, PR_EMAIL_ADDRESS))
        kind = {1: "to", 2: "cc", 3: "bcc"}.get(pint(p, PR_RECIPIENT_TYPE) or 1, "to")
        if addr or name:
            out[kind].append(email.utils.formataddr((name or "", addr or "")) if addr else name)
    return out


def utc(dt):
    if dt is None:
        return None
    return dt.replace(tzinfo=datetime.timezone.utc) if dt.tzinfo is None else dt


def safe_header(value):
    value = re.sub(r"\r?\n(?=[ \t])", "", value).replace("\r", " ").replace("\n", " ")
    try:
        value.encode("ascii")
        return value
    except UnicodeEncodeError:
        return email.header.Header(value, "utf-8")


# --------------------------------------------------------------------------- building MIME

def extract(message, depth=0):
    """Read everything needed from a pypff message into a plain dict."""
    p = props(message)
    cpid = pint(p, PR_INTERNET_CPID)
    try:
        headers = message.transport_headers
    except Exception:
        headers = None
    data = {
        "headers": headers,
        "subject": pstr(p, PR_SUBJECT) or (message.subject or ""),
        "sender_name": pstr(p, PR_SENDER_NAME) or message.sender_name,
        "sender_addr": smtp_address(pstr(p, PR_SENDER_SMTP), pstr(p, PR_SENDER_EMAIL),
                                    pstr(p, PR_SENT_REPRESENTING_SMTP), pstr(p, PR_SENT_REPRESENTING_EMAIL)),
        "recipients": recipients(message),
        "message_id": pstr(p, PR_INTERNET_MESSAGE_ID),
        "in_reply_to": pstr(p, PR_IN_REPLY_TO),
        "sent": utc(message.client_submit_time),
        "received": utc(message.delivery_time) or utc(message.client_submit_time) or utc(message.creation_time),
        "read": bool((pint(p, PR_MESSAGE_FLAGS) or 0) & MSGFLAG_READ),
        "text": decode_body(message.plain_text_body, cpid),
        "html": decode_body(message.html_body, cpid),
        "rtf": None,
        "attachments": [],
    }
    if data["text"] is None and data["html"] is None:
        try:
            data["rtf"] = message.rtf_body
        except Exception:
            pass
    for i in range(message.number_of_attachments):
        try:
            att = message.get_attachment(i)
        except Exception:
            continue
        ap = props(att)
        if pint(ap, PR_ATTACH_METHOD) == ATTACH_EMBEDDED_MSG:
            inner = None
            if depth < 3:
                try:
                    sub = att.get_sub_item(0) if att.number_of_sub_items else None
                    if sub is not None and hasattr(sub, "transport_headers"):
                        inner = extract(sub, depth + 1)
                except Exception:
                    inner = None
            if inner is not None:
                data["attachments"].append({"embedded": inner})
            continue
        size = att.size or 0
        try:
            content = att.read_buffer(size) if size else b""
        except Exception:
            continue
        name = (getattr(att, "long_filename", None) or pstr(ap, PR_ATTACH_LONG_FILENAME)
                or pstr(ap, PR_ATTACH_FILENAME) or "attachment-%d" % (i + 1))
        data["attachments"].append({
            "name": name,
            "mime": pstr(ap, PR_ATTACH_MIME_TAG) or mimetypes.guess_type(name)[0] or "application/octet-stream",
            "content_id": pstr(ap, PR_ATTACH_CONTENT_ID),
            "data": content,
        })
    return data


def stable_message_id(d):
    h = hashlib.sha1()
    for part in (d["subject"], d["sender_addr"], d["sender_name"], str(d["sent"]), str(d["received"]),
                 (d["text"] or "")[:2000], (d["html"] or "")[:2000]):
        h.update((part or "").encode("utf-8", "replace") + b"\x00")
    return "<pst-import.%s@localhost>" % h.hexdigest()


def _text_part(content, subtype):
    cs = Charset("utf-8")
    cs.body_encoding = QP  # compact for mostly-English text (base64 would add 33%)
    return MIMEText(content, subtype, cs)


def build_body(d):
    text, html = d["text"], d["html"]
    if text is not None and html is not None:
        body = MIMEMultipart("alternative")
        body.attach(_text_part(text, "plain"))
        body.attach(_text_part(html, "html"))
        return body
    if html is not None:
        return _text_part(html, "html")
    return _text_part(text or "", "plain")


def attachment_part(att):
    if "embedded" in att:
        return MIMEMessage(build_mime(att["embedded"]))
    maintype, _, subtype = att["mime"].partition("/")
    part = MIMEBase(maintype or "application", subtype or "octet-stream")
    part.set_payload(att["data"])
    email.encoders.encode_base64(part)
    name = att["name"]
    try:
        name.encode("ascii")
        part.add_header("Content-Disposition", "attachment", filename=name)
    except UnicodeEncodeError:
        part.add_header("Content-Disposition", "attachment", filename=("utf-8", "", name))
    if att.get("content_id"):
        part.add_header("Content-ID", "<%s>" % att["content_id"].strip("<>"))
    return part


def build_mime(d):
    """Build an email.message.Message from extract() output."""
    attachments = list(d["attachments"])
    if d.get("rtf"):
        attachments.append({"name": "message.rtf", "mime": "application/rtf", "data": d["rtf"]})
    body = build_body(d)
    if attachments:
        msg = MIMEMultipart("mixed")
        msg.attach(body)
        for att in attachments:
            msg.attach(attachment_part(att))
    else:
        msg = body

    present = set()
    if d["headers"]:
        parsed = email.parser.Parser(policy=email.policy.compat32).parsestr(d["headers"], headersonly=True)
        for key, value in parsed.items():
            if key.lower() in DROP_HEADERS:
                continue
            msg[key] = safe_header(value)
            present.add(key.lower())

    if "from" not in present and (d["sender_addr"] or d["sender_name"]):
        msg["From"] = safe_header(email.utils.formataddr((d["sender_name"] or "", d["sender_addr"] or ""))
                                  if d["sender_addr"] else d["sender_name"])
    for kind, header in (("to", "To"), ("cc", "Cc"), ("bcc", "Bcc")):
        if header.lower() not in present and d["recipients"][kind]:
            msg[header] = safe_header(", ".join(d["recipients"][kind]))
    if "subject" not in present:
        msg["Subject"] = safe_header(d["subject"] or "")
    if "date" not in present and (d["sent"] or d["received"]):
        msg["Date"] = email.utils.format_datetime(d["sent"] or d["received"])
    if "message-id" not in present:
        msg["Message-ID"] = d["message_id"] or stable_message_id(d)
    if "in-reply-to" not in present and d["in_reply_to"]:
        msg["In-Reply-To"] = d["in_reply_to"]
    if "mime-version" not in {k.lower() for k in msg.keys()}:
        msg["MIME-Version"] = "1.0"
    return msg


def to_bytes(msg):
    return msg.as_bytes(policy=email.policy.compat32.clone(linesep="\r\n"))


def message_id_of(msg):
    return dd._norm(msg.get("Message-ID"))


# --------------------------------------------------------------------------- walking the PST

def is_mail(item):
    if not hasattr(item, "transport_headers"):
        return False
    cls = (pstr(props(item), PR_MESSAGE_CLASS) or "ipm.note").lower()
    return cls.startswith(MAIL_CLASSES)


def mail_root(pst):
    """The folder that holds the user's folders ("Top of Personal Folders" / IPM_SUBTREE)."""
    root = pst.root_folder
    queue = [root]
    while queue:
        f = queue.pop(0)
        name = (f.name or "").strip()
        if f is not root and (name.lower().startswith("top of ") or name == "IPM_SUBTREE"):
            if f.number_of_sub_folders:
                return f
        if f is root or name.lower().startswith("root - mailbox"):
            queue.extend(f.get_sub_folder(i) for i in range(f.number_of_sub_folders))
    return root


def walk(folder, path=()):
    """Yield (path_tuple, folder) for every folder below `folder`."""
    for i in range(folder.number_of_sub_folders):
        sub = folder.get_sub_folder(i)
        name = (sub.name or "Unnamed").strip()
        yield path + (name,), sub
        for item in walk(sub, path + (name,)):
            yield item


def skipped(path, skip):
    skip = [s.lower() for s in skip]
    return any(part.lower() in skip or any(part.lower().startswith(s + " (") for s in skip) for part in path)


def imap_utf7(s):
    """Encode a folder name in IMAP's modified UTF-7."""
    out, buf = [], []

    def flush():
        if buf:
            b64 = base64.b64encode("".join(buf).encode("utf-16-be")).decode().rstrip("=")
            out.append("&" + b64.replace("/", ",") + "-")
            del buf[:]

    for ch in s:
        if 0x20 <= ord(ch) <= 0x7E:
            flush()
            out.append("&-" if ch == "&" else ch)
        else:
            buf.append(ch)
    flush()
    return "".join(out)


def dest_folder(target, name, path, delim):
    parts = [p for p in target.split(delim) if p] + [name] + list(path)
    return delim.join(imap_utf7(p.replace(delim, "-").strip() or "Unnamed") for p in parts)


# --------------------------------------------------------------------------- IMAP side

class Uploader:
    def __init__(self, args):
        self.args = args
        self.conn = dd.connect(args)
        self.folders = set()
        self.delim = "/"
        self.refresh_folders()

    def refresh_folders(self):
        typ, data = self.conn.list()
        for line in data if typ == "OK" else []:
            text = line.decode("utf-8", "replace") if isinstance(line, bytes) else str(line)
            m = dd._LIST_RE.match(text.strip())
            if m and m.group("delim") != "NIL":
                self.delim = m.group("delim")[1:-1].replace("\\\\", "\\")
            parsed = dd.parse_list_line(line)
            if parsed:
                self.folders.add(parsed[1])

    def reconnect(self):
        print("    connection lost - reconnecting ...")
        try:
            self.conn.logout()
        except Exception:
            pass
        time.sleep(5)
        self.conn = dd.connect(self.args, quiet=True)

    def existing_message_ids(self, folders):
        ids = set()
        for folder in folders:
            typ, _ = self.conn.select(dd.quote_mailbox(folder), readonly=True)
            if typ != "OK":
                continue
            for _, _, hdr in dd.fetch_headers(self.conn):
                msgid = dd._norm(email.message_from_bytes(hdr).get("Message-ID"))
                if msgid:
                    ids.add(msgid)
            self.conn.close()
        return ids

    def ensure_folder(self, name):
        if name in self.folders:
            return
        parts = name.split(self.delim)
        for i in range(1, len(parts) + 1):
            sub = self.delim.join(parts[:i])
            if sub in self.folders:
                continue
            typ, data = self.conn.create(dd.quote_mailbox(sub))
            if typ != "OK" and b"exist" not in b" ".join(x for x in data if isinstance(x, bytes)).lower():
                raise RuntimeError("Could not create folder %s: %r" % (sub, data))
            self.conn.subscribe(dd.quote_mailbox(sub))
            self.folders.add(sub)

    def append(self, folder, raw, date, seen):
        flags = r"(\Seen)" if seen else None
        when = imaplib.Time2Internaldate(date) if date else None
        for attempt in (1, 2):
            try:
                typ, data = self.conn.append(dd.quote_mailbox(folder), flags, when, raw)
                if typ != "OK":
                    return " ".join(x.decode("utf-8", "replace") if isinstance(x, bytes) else str(x)
                                    for x in data)
                return None
            except (imaplib.IMAP4.abort, OSError) as exc:
                if attempt == 2:
                    return str(exc)
                self.reconnect()
            except imaplib.IMAP4.error as exc:
                return str(exc)


# --------------------------------------------------------------------------- main

def plan_pst(path, args):
    """Open a PST and return (name, [(path_tuple, folder, n_mail)], skipped_folders)."""
    import pypff
    pst = pypff.file()
    pst.open(path)
    root = mail_root(pst)
    name = args.name if args.name and len(args.pst) == 1 else os.path.splitext(os.path.basename(path))[0]
    folders, skipped_list = [], []
    for fpath, folder in walk(root):
        n = 0
        for i in range(folder.number_of_sub_messages):
            try:
                if is_mail(folder.get_sub_message(i)):
                    n += 1
            except Exception:
                pass
        if not n:
            continue
        if skipped(fpath, args.skip):
            skipped_list.append(("/".join(fpath), n))
        else:
            folders.append((fpath, folder, n))
    return pst, name, folders, skipped_list


def human(n):
    return dd.human(n)


def main(argv=None):
    p = argparse.ArgumentParser(description="Upload emails from Outlook PST/OST files to IMAP.",
                                formatter_class=argparse.RawDescriptionHelpFormatter,
                                epilog=__doc__.split("Examples", 1)[1])
    p.add_argument("pst", nargs="+", help="PST/OST file(s) to import")
    p.add_argument("--host", default="netsol-imap-oxcs.hostingplatform.com", help="IMAP server")
    p.add_argument("--port", type=int, default=None)
    p.add_argument("--starttls", action="store_true")
    p.add_argument("--timeout", type=float, default=30)
    p.add_argument("--user", required=True, help="login / email address")
    p.add_argument("--target", default="INBOX/Other",
                   help="server folder to put each PST under (default INBOX/Other)")
    p.add_argument("--name", help="folder name for the PST (default: the PST file name; only with one PST)")
    p.add_argument("--skip", action="append", default=None,
                   help="PST folder name to skip (repeatable). Default: %s" % ", ".join(DEFAULT_SKIP))
    p.add_argument("--include-all", action="store_true", help="don't skip Deleted Items, Junk E-mail, etc.")
    p.add_argument("--allow-copies", action="store_true",
                   help="upload even if the same email already exists on the server")
    p.add_argument("--upload", action="store_true", help="actually upload (otherwise preview only)")
    p.add_argument("--yes", action="store_true", help="don't ask for confirmation")
    args = p.parse_args(argv)
    args.skip = [] if args.include_all else (args.skip if args.skip is not None else DEFAULT_SKIP)

    try:
        import pypff  # noqa: F401
    except ImportError:
        sys.exit("The PST reader isn't installed. Run this once, then try again:\n"
                 "    python -m pip install libpff-python")

    for path in args.pst:
        if not os.path.isfile(path):
            sys.exit("File not found: %s" % path)

    plans = []
    for path in args.pst:
        print("Reading %s ..." % path)
        try:
            pst, name, folders, skipped_list = plan_pst(path, args)
        except Exception as exc:
            sys.exit("Could not open %s: %s\n(Password-protected PSTs must have the password removed in "
                     "Outlook first.)" % (path, exc))
        plans.append((path, pst, name, folders, skipped_list))
        for fpath, _, n in folders:
            print("    %-50s %6d emails" % ("/".join(fpath), n))
        if not folders and not skipped_list:
            print("    (no emails found in this file)")
        for fname, n in skipped_list:
            print("    %-50s %6d emails  (skipped - use --include-all to import)" % (fname, n))

    up = Uploader(args)
    known = set()
    if not args.allow_copies:
        print("\nChecking which emails are already on the server (this can take a few minutes) ...")
        known = up.existing_message_ids(sorted(up.folders))
        print("    %d emails on the server" % len(known))

    if args.upload:
        print()
        if not args.yes and input("Upload now? [y/N] ").strip().lower() not in ("y", "yes"):
            print("Aborted.")
            return 1
    else:
        print("\nPREVIEW - nothing will be uploaded. Add --upload to import.\n")

    errors = []
    totals = {"new": 0, "dupe": 0, "bytes": 0, "failed": 0}
    log_path = os.path.join(os.getcwd(), "pst_import_errors.txt")
    for path, pst, name, folders, _ in plans:
        print("%s -> %s" % (os.path.basename(path), dest_folder(args.target, name, (), up.delim)))
        for fpath, folder, _ in folders:
            dest = dest_folder(args.target, name, fpath, up.delim)
            new = dupe = failed = size = 0
            for i in range(folder.number_of_sub_messages):
                try:
                    item = folder.get_sub_message(i)
                    if not is_mail(item):
                        continue
                    d = extract(item)
                    msg = build_mime(d)
                    raw = to_bytes(msg)
                except Exception as exc:
                    failed += 1
                    errors.append("%s | item %d | could not read: %s" % (dest, i, exc))
                    continue
                msgid = message_id_of(msg)
                if msgid in known:
                    dupe += 1
                    continue
                if args.upload:
                    up.ensure_folder(dest)
                    err = up.append(dest, raw, d["received"], d["read"])
                    if err:
                        failed += 1
                        errors.append("%s | %s | %s" % (dest, d["subject"], err))
                        if "quota" in err.lower():
                            print("    Server says the mailbox is full - stopping.")
                            break
                        continue
                known.add(msgid)
                new += 1
                size += len(raw)
                if args.upload and new % 200 == 0:
                    print("    ... %s: %d uploaded" % (dest, new))
            print("    %-55s %6d %s, %5d already on server%s  (%s)" % (
                dest, new, "uploaded" if args.upload else "to upload", dupe,
                ", %d failed" % failed if failed else "", human(size)))
            totals["new"] += new
            totals["dupe"] += dupe
            totals["failed"] += failed
            totals["bytes"] += size

    print("\n%s: %d emails (%s), %d already on the server, %d failed." % (
        "Uploaded" if args.upload else "Would upload", totals["new"], human(totals["bytes"]),
        totals["dupe"], totals["failed"]))
    if errors:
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
