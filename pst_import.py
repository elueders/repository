#!/usr/bin/env python3
"""
pst_import.py - upload the emails in Outlook .pst / .ost files to an IMAP account.

Give it PST files or whole folders (searched including subfolders). By default
each PST becomes its own folder tree on the server:
    INBOX/Other/<pst file name>/<the PST's own folders>
With --name, ALL the PSTs are merged into one tree, INBOX/Other/<name>/...
Only emails are imported - calendar items, meeting invitations/responses,
contacts, tasks and notes are skipped. Original dates, read/unread state and attachments are kept.

Duplicates are removed: an email (same Message-ID) is uploaded only once even
if it is in several PSTs, and emails already on the server are skipped. That
also makes it safe to re-run: an interrupted import just continues. When the
same email is in several PSTs, the copy from the largest PST is kept.

--export FOLDER is the consolidation step: it merges all the PSTs and writes
each unique email once as an .eml file, in a folder tree that mirrors the
PSTs' folders. Review/prune that folder, then upload it with eml_upload.py.
Without --user it works offline.

SAFE BY DEFAULT: without --upload it only previews what it would do.

Needs the PST reader once:    pip install libpff-python
and imap_dedupe.py in the same folder as this script.

Examples
--------
  # Merge + dedupe every PST in a folder and its subfolders - preview only
  python pst_import.py --user me@example.com --name "Email Archive" "\\\\NAS\\Shared\\Email Archive"

  # Consolidate into a reviewable folder of .eml files (offline), then upload that with eml_upload.py
  python pst_import.py --export "D:\\Merged Email" "\\\\NAS\\Shared\\Email Archive"

  # Upload it
  python pst_import.py --user me@example.com --name "Email Archive" --upload "\\\\NAS\\Shared\\Email Archive"

  # One PST, own folder named after the file
  python pst_import.py --user me@example.com --upload "C:\\Mail\\Old Archive.pst"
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

# Meeting invitations/responses (IPM.Schedule.Meeting.*) are calendar traffic and are skipped.
MAIL_CLASSES = ("ipm.note", "report.", "ipm.post")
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
        self.flags = {}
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
                self.flags[parsed[1]] = {f.lower() for f in parsed[0]}

    RETRIES = 4

    def reconnect(self, attempt=1):
        """Open a fresh connection (the server may drop idle or flaky connections)."""
        print("    connection lost - reconnecting ...")
        try:
            self.conn.logout()
        except Exception:
            pass
        for tries in range(1, self.RETRIES + 1):
            time.sleep(5 * attempt * tries)
            try:
                self.conn = dd.connect(self.args, quiet=True)
                return
            except SystemExit:  # dd.connect exits when the server can't be reached
                if tries == self.RETRIES:
                    raise
                print("    server not reachable yet - trying again ...")

    def _call(self, fn):
        """Run fn(conn); if the connection drops, reconnect and try again (a few times)."""
        for attempt in range(1, self.RETRIES + 1):
            try:
                return fn(self.conn)
            except (imaplib.IMAP4.abort, OSError):
                if attempt == self.RETRIES:
                    raise
                self.reconnect(attempt)

    def ensure_alive(self):
        """Make sure the connection still works, e.g. after waiting for a "Continue?" answer."""
        self._call(lambda c: c.noop())

    def existing_message_ids(self, folders):
        def scan(conn, folder):
            found = set()
            typ, _ = conn.select(dd.quote_mailbox(folder), readonly=True)
            if typ != "OK":
                return found
            for _, _, hdr in dd.fetch_headers(conn):
                msgid = dd._norm(email.message_from_bytes(hdr).get("Message-ID"))
                if msgid:
                    found.add(msgid)
            conn.close()
            return found

        ids = set()
        for folder in folders:
            ids |= self._call(lambda c: scan(c, folder))
        return ids

    def ensure_folder(self, name):
        if name in self.folders:
            return
        parts = name.split(self.delim)
        for i in range(1, len(parts) + 1):
            sub = self.delim.join(parts[:i])
            if sub in self.folders:
                continue
            typ, data = self._call(lambda c: c.create(dd.quote_mailbox(sub)))
            if typ != "OK" and b"exist" not in b" ".join(x for x in data if isinstance(x, bytes)).lower():
                raise RuntimeError("Could not create folder %s: %r" % (sub, data))
            self._call(lambda c: c.subscribe(dd.quote_mailbox(sub)))
            self.folders.add(sub)

    def append(self, folder, raw, date, seen):
        """Upload one email. Returns None on success, else the error text."""
        flags = r"(\Seen)" if seen else None
        when = imaplib.Time2Internaldate(date) if date else None
        try:
            typ, data = self._call(lambda c: c.append(dd.quote_mailbox(folder), flags, when, raw))
        except (imaplib.IMAP4.abort, OSError, imaplib.IMAP4.error) as exc:
            return str(exc)
        if typ != "OK":
            return " ".join(x.decode("utf-8", "replace") if isinstance(x, bytes) else str(x) for x in data)
        return None


# --------------------------------------------------------------------------- main

PST_EXTENSIONS = (".pst", ".ost")
DEFAULT_TYPES = ".pst,.ost,.bak"
PST_SIGNATURE = b"!BDN"  # first 4 bytes of every Outlook PST/OST file


def is_outlook_file(path):
    try:
        with open(path, "rb") as fh:
            return fh.read(4) == PST_SIGNATURE
    except OSError:
        return False


def find_psts(paths, types=DEFAULT_TYPES):
    """
    Expand folders (recursively) into Outlook data files; largest first, no repeats.
    `types` is a comma-separated list of extensions to look for. Files other than
    .pst/.ost (e.g. .bak backups) are only used if their content is a real PST.
    """
    exts = tuple(e.strip().lower() if e.strip().startswith(".") else "." + e.strip().lower()
                 for e in types.split(",") if e.strip())
    found = []
    for path in paths:
        if os.path.isdir(path):
            for dirpath, dirnames, filenames in os.walk(path):
                dirnames.sort()
                for fn in sorted(filenames):
                    full = os.path.join(dirpath, fn)
                    if not fn.lower().endswith(exts):
                        continue
                    if fn.lower().endswith(PST_EXTENSIONS) or is_outlook_file(full):
                        found.append(full)
        elif os.path.isfile(path):
            found.append(path)
        else:
            sys.exit("Not found: %s" % path)
    unique, seen = [], set()
    for f in found:
        key = os.path.abspath(f)
        if key not in seen:
            seen.add(key)
            unique.append(f)
    # Largest (usually most complete) archive first: when the same email is in two PSTs,
    # the copy that is kept is the one from the larger file, in that file's folder.
    return sorted(unique, key=lambda f: -os.path.getsize(f))


def plan_pst(path, args):
    """Open a PST and return (pst, [(path_tuple, folder, n_mail)], skipped_folders)."""
    import pypff
    pst = pypff.file()
    pst.open(path)
    root = mail_root(pst)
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
    return pst, folders, skipped_list


def human(n):
    return dd.human(n)


_BAD_FILENAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]+')


def safe_filename(text, limit=60):
    text = _BAD_FILENAME.sub("_", text or "").strip(" .")
    return (text[:limit].rstrip(" .") or "no subject")


def export_eml(export_dir, path_parts, counter, d, raw):
    """Write one email as an .eml file into export_dir/<folders>/."""
    folder = os.path.join(export_dir, *[safe_filename(p, 80) for p in path_parts])
    os.makedirs(folder, exist_ok=True)
    when = d["received"] or d["sent"]
    stamp = when.strftime("%Y-%m-%d") if when else "undated"
    unread = "" if d["read"] else " [unread]"
    fn = os.path.join(folder, "%s %06d %s%s.eml" % (stamp, counter, safe_filename(d["subject"]), unread))
    with open(fn, "wb") as fh:
        fh.write(raw)
    if when:
        try:
            ts = when.timestamp()
            os.utime(fn, (ts, ts))
        except (OverflowError, OSError, ValueError):
            pass


def main(argv=None):
    p = argparse.ArgumentParser(description="Upload emails from Outlook PST/OST files to IMAP.",
                                formatter_class=argparse.RawDescriptionHelpFormatter,
                                epilog=__doc__.split("Examples", 1)[1])
    p.add_argument("pst", nargs="+", help="PST/OST file(s), or folder(s) to search for them (incl. subfolders)")
    p.add_argument("--types", default=DEFAULT_TYPES,
                   help="file types to look for in folders (default %s). Files other than .pst/.ost are "
                        "used only if they really are Outlook data files, e.g. Outlook .bak backups. "
                        "Use --types .bak to process only the .bak files" % DEFAULT_TYPES)
    p.add_argument("--host", default="netsol-imap-oxcs.hostingplatform.com", help="IMAP server")
    p.add_argument("--port", type=int, default=None)
    p.add_argument("--starttls", action="store_true")
    p.add_argument("--timeout", type=float, default=30)
    p.add_argument("--user", help="login / email address (leave out to work offline: preview/--export only)")
    p.add_argument("--target", default="INBOX/Other",
                   help="server folder to put the import under (default INBOX/Other)")
    p.add_argument("--name", help="merge ALL the PSTs into one folder tree with this name. Without it, "
                                  "each PST gets its own folder named after the file")
    p.add_argument("--skip", action="append", default=None,
                   help="PST folder name to skip (repeatable). Default: %s" % ", ".join(DEFAULT_SKIP))
    p.add_argument("--include-all", action="store_true", help="don't skip Deleted Items, Junk E-mail, etc.")
    p.add_argument("--allow-copies", action="store_true",
                   help="upload even if the same email already exists on the server")
    p.add_argument("--export", metavar="FOLDER",
                   help="consolidate: merge all the PSTs and write each unique email once as an .eml file "
                        "into FOLDER (must be new or empty). Review it, then upload it with eml_upload.py")
    p.add_argument("--new-only", action="store_true",
                   help="with --export and --user: export only emails that aren't in your mailbox yet")
    p.add_argument("--upload", action="store_true", help="actually upload (otherwise preview only)")
    p.add_argument("--yes", action="store_true", help="don't ask for confirmation")
    args = p.parse_args(argv)
    args.skip = [] if args.include_all else (args.skip if args.skip is not None else DEFAULT_SKIP)
    if args.upload and not args.user:
        p.error("--upload needs --user")
    if args.new_only and not (args.export and args.user):
        p.error("--new-only needs both --export and --user")
    if args.export:
        if args.upload:
            p.error("use --export first, review the folder, then upload it with eml_upload.py")
        if os.path.isdir(args.export) and os.listdir(args.export):
            sys.exit("The export folder isn't empty: %s\nChoose a new folder (or delete its contents) so the "
                     "result contains each email only once." % args.export)

    try:
        import pypff  # noqa: F401
    except ImportError:
        sys.exit("The PST reader isn't installed. Run this once, then try again:\n"
                 "    python -m pip install libpff-python")

    if args.user:
        # Ask for (and check) the password now, not after hours of reading the PSTs.
        # The connection is closed again; it is reopened with the same password later.
        probe = dd.connect(args)
        try:
            probe.logout()
        except Exception:
            pass

    files = find_psts(args.pst, args.types)
    if not files:
        sys.exit("No Outlook data files (%s) found in: %s" % (args.types, ", ".join(args.pst)))
    print("Found %d Outlook file(s), %s in total:" % (len(files), human(sum(os.path.getsize(f) for f in files))))
    for f in files:
        print("    %10s  %s" % (human(os.path.getsize(f)), f))

    errors = []
    plans = []
    for path in files:
        print("\nReading %s ..." % path)
        try:
            pst, folders, skipped_list = plan_pst(path, args)
        except Exception as exc:
            print("    ! could not open it (%s) - skipping this file. Password-protected PSTs must have "
                  "the password removed in Outlook first." % exc)
            errors.append("%s | could not open: %s" % (path, exc))
            continue
        name = args.name or os.path.splitext(os.path.basename(path))[0]
        plans.append((path, pst, name, folders))
        for fpath, _, n in folders:
            print("    %-50s %6d emails" % ("/".join(fpath), n))
        if not folders and not skipped_list:
            print("    (no emails found in this file)")
        for fname, n in skipped_list:
            print("    %-50s %6d emails  (skipped - use --include-all to import)" % (fname, n))

    up = None
    delim = "/"
    on_server = set()
    if args.user:
        up = Uploader(args)
        delim = up.delim
        if not args.allow_copies:
            print("\nChecking which emails are already on the server (this can take a few minutes) ...")
            on_server = up.existing_message_ids(sorted(up.folders))
            print("    %d emails on the server" % len(on_server))

    print()
    if args.upload:
        if not args.yes and input("Upload now? [y/N] ").strip().lower() not in ("y", "yes"):
            print("Aborted.")
            return 1
        up.ensure_alive()
    else:
        print("PREVIEW - nothing will be uploaded.%s\n" % (
            " Add --upload to import." if args.user else " (offline: add --user to compare with your mailbox)"))

    seen = set()        # Message-IDs already handled in this run (duplicates between/within PSTs)
    summary = {}        # dest folder -> [new, dup_in_archive, dup_on_server, failed, bytes]
    counter = 0
    stop = False
    for path, pst, name, folders in plans:
        print("Processing %s ..." % os.path.basename(path))
        for fpath, folder, _ in folders:
            dest = ("/".join(fpath) if args.export else dest_folder(args.target, name, fpath, delim))
            row = summary.setdefault(dest, [0, 0, 0, 0, 0])
            for i in range(folder.number_of_sub_messages):
                try:
                    item = folder.get_sub_message(i)
                    if not is_mail(item):
                        continue
                    # Fast path: most emails carry their Message-ID as a property, so a duplicate
                    # can be skipped before its body and attachments are read.
                    quick = dd._norm(pstr(props(item), PR_INTERNET_MESSAGE_ID))
                    if quick and quick in seen:
                        row[1] += 1
                        continue
                    if quick and quick in on_server and (args.new_only or not args.export):
                        row[2] += 1
                        seen.add(quick)
                        continue
                    d = extract(item)
                    msg = build_mime(d)
                    raw = to_bytes(msg)
                except Exception as exc:
                    row[3] += 1
                    errors.append("%s | %s | item %d | could not read: %s" % (path, "/".join(fpath), i, exc))
                    continue
                msgid = message_id_of(msg)
                if msgid in seen:
                    row[1] += 1
                    continue
                if msgid in on_server:
                    row[2] += 1
                    seen.add(msgid)
                    if args.export and not args.new_only:  # export holds the whole merged archive
                        counter += 1
                        export_eml(args.export, list(fpath), counter, d, raw)
                    continue
                if args.upload:
                    up.ensure_folder(dest)
                    err = up.append(dest, raw, d["received"], d["read"])
                    if err:
                        row[3] += 1
                        errors.append("%s | %s | %s" % (dest, d["subject"], err))
                        if "quota" in err.lower():
                            print("    Server says the mailbox is full - stopping.")
                            stop = True
                            break
                        continue
                seen.add(msgid)
                counter += 1
                row[0] += 1
                row[4] += len(raw)
                if args.export:
                    export_eml(args.export, list(fpath), counter, d, raw)
                if counter % 500 == 0:
                    print("    ... %d emails %s so far" % (counter, "uploaded" if args.upload else "processed"))
            if stop:
                break
        if stop:
            break

    verb = "uploaded" if args.upload else ("unique" if args.export else "to upload")
    print("\nResult (merged across all files):")
    print("    %-55s %8s %10s %10s %8s %10s" % ("Exported folder" if args.export else "Server folder", verb, "dup-archive", "on-server", "failed", "size"))
    tot = [0, 0, 0, 0, 0]
    for dest in sorted(summary):
        row = summary[dest]
        tot = [a + b for a, b in zip(tot, row)]
        print("    %-55s %8d %10d %10d %8d %10s" % (dest, row[0], row[1], row[2], row[3], human(row[4])))
    print("    %-55s %8d %10d %10d %8d %10s" % ("TOTAL", tot[0], tot[1], tot[2], tot[3], human(tot[4])))
    print("\n%d unique emails%s (%s). Skipped %d duplicates within the archive files%s.%s" % (
        tot[0], "" if verb == "unique" else " " + verb, human(tot[4]), tot[1],
        " and %d already in your mailbox" % tot[2] if args.user else "",
        " %d failed." % tot[3] if tot[3] else ""))
    if args.export:
        print("\nConsolidated archive written to: %s" % os.path.abspath(args.export))
        print("Review it in File Explorer (double-click an .eml to open it; delete anything you don't want),")
        print("then preview the upload with:")
        print('    python eml_upload.py --user YOUR@EMAIL --name "%s" "%s"' % (
            args.name or os.path.basename(os.path.abspath(args.export)), os.path.abspath(args.export)))
    if errors:
        log_path = os.path.join(os.getcwd(), "pst_import_errors.txt")
        with open(log_path, "w", encoding="utf-8") as fh:
            fh.write("\n".join(errors) + "\n")
        print("Details of failures: %s" % log_path)
    if up:
        try:
            up.conn.logout()
        except Exception:
            pass
    return 0


if __name__ == "__main__":
    sys.exit(main())
