import datetime
import email
import email.policy
import unittest

import pst_import as pi

UTC = datetime.timezone.utc


def data(**kw):
    d = {
        "headers": None, "subject": "Hello", "sender_name": "Erik", "sender_addr": "erik@example.com",
        "recipients": {"to": ["Bob <bob@example.com>"], "cc": [], "bcc": []},
        "message_id": "<abc@example.com>", "in_reply_to": None,
        "sent": datetime.datetime(2020, 5, 1, 12, 0, tzinfo=UTC),
        "received": datetime.datetime(2020, 5, 1, 12, 1, tzinfo=UTC),
        "read": True, "text": "plain body", "html": None, "rtf": None, "attachments": [],
    }
    d.update(kw)
    return d


def parse(msg):
    return email.message_from_bytes(pi.to_bytes(msg), policy=email.policy.default)


class BuildMime(unittest.TestCase):
    def test_synthesized_headers_when_no_transport_headers(self):
        m = parse(pi.build_mime(data()))
        self.assertEqual(m["From"], "Erik <erik@example.com>")
        self.assertEqual(m["To"], "Bob <bob@example.com>")
        self.assertEqual(m["Subject"], "Hello")
        self.assertEqual(m["Message-ID"], "<abc@example.com>")
        self.assertEqual(m["Date"].datetime, datetime.datetime(2020, 5, 1, 12, 0, tzinfo=UTC))
        self.assertEqual(m.get_content().strip(), "plain body")

    def test_transport_headers_kept_and_content_headers_replaced(self):
        hdrs = ("Received: from a\r\n\tby b; Wed, 9 Apr 2014 12:00:00 -0400\r\nFrom: X <x@example.com>\r\n"
                "Subject: Orig\r\nMessage-ID: <orig@x>\r\nContent-Type: multipart/alternative;\r\n"
                "\tboundary=\"zzz\"\r\nMIME-Version: 1.0\r\n\r\n")
        m = parse(pi.build_mime(data(headers=hdrs, html="<p>hi</p>", text=None)))
        self.assertEqual(m["From"], "X <x@example.com>")
        self.assertEqual(m["Subject"], "Orig")
        self.assertEqual(m["Message-ID"], "<orig@x>")
        self.assertEqual(m.get_content_type(), "text/html")
        self.assertEqual(len(m.get_all("MIME-Version")), 1)
        self.assertIn("by b", m["Received"])

    def test_text_and_html_become_alternative(self):
        m = parse(pi.build_mime(data(html="<b>x</b>")))
        self.assertEqual(m.get_content_type(), "multipart/alternative")
        self.assertEqual([p.get_content_type() for p in m.iter_parts()], ["text/plain", "text/html"])

    def test_attachments_and_unicode(self):
        att = {"name": "Résumé.pdf", "mime": "application/pdf", "content_id": None, "data": b"%PDF-1.4 \x00\xff"}
        m = parse(pi.build_mime(data(subject="Grüße ✓", text="Ünïcode body", attachments=[att])))
        self.assertEqual(m["Subject"], "Grüße ✓")
        self.assertEqual(m.get_content_type(), "multipart/mixed")
        parts = list(m.iter_attachments())
        self.assertEqual(parts[0].get_filename(), "Résumé.pdf")
        self.assertEqual(parts[0].get_content(), b"%PDF-1.4 \x00\xff")
        self.assertIn("Ünïcode body", m.get_body().get_content())

    def test_embedded_message(self):
        inner = data(subject="Forwarded one", message_id="<inner@x>")
        m = parse(pi.build_mime(data(attachments=[{"embedded": inner}])))
        part = list(m.iter_attachments())[0]
        self.assertEqual(part.get_content_type(), "message/rfc822")
        self.assertEqual(part.get_content()["Subject"], "Forwarded one")

    def test_rtf_only_body_attached(self):
        m = parse(pi.build_mime(data(text=None, rtf=b"{\\rtf1 hi}")))
        self.assertEqual(list(m.iter_attachments())[0].get_filename(), "message.rtf")

    def test_missing_message_id_is_stable(self):
        a = pi.build_mime(data(message_id=None))
        b = pi.build_mime(data(message_id=None))
        self.assertTrue(a["Message-ID"].startswith("<pst-import."))
        self.assertEqual(a["Message-ID"], b["Message-ID"])
        self.assertNotEqual(a["Message-ID"], pi.build_mime(data(message_id=None, subject="Other"))["Message-ID"])

    def test_crlf_line_endings(self):
        raw = pi.to_bytes(pi.build_mime(data(text="a\nb")))
        self.assertNotIn(b"\n", raw.replace(b"\r\n", b""))


class Helpers(unittest.TestCase):
    def test_imap_utf7(self):
        self.assertEqual(pi.imap_utf7("Inbox"), "Inbox")
        self.assertEqual(pi.imap_utf7("A&B"), "A&-B")
        self.assertEqual(pi.imap_utf7("Entwürfe"), "Entw&APw-rfe")

    def test_dest_folder(self):
        self.assertEqual(pi.dest_folder("INBOX/Other", "Old 2019", ("Inbox", "Clients/Big"), "/"),
                         "INBOX/Other/Old 2019/Inbox/Clients-Big")
        self.assertEqual(pi.dest_folder("INBOX.Other", "p", ("Sent",), "."), "INBOX.Other.p.Sent")

    def test_skipped(self):
        self.assertTrue(pi.skipped(("Deleted Items",), pi.DEFAULT_SKIP))
        self.assertTrue(pi.skipped(("Inbox", "Junk E-mail"), pi.DEFAULT_SKIP))
        self.assertTrue(pi.skipped(("Sync Issues (This computer only)",), pi.DEFAULT_SKIP))
        self.assertFalse(pi.skipped(("Inbox", "Clients"), pi.DEFAULT_SKIP))

    def test_smtp_address(self):
        self.assertEqual(pi.smtp_address("/O=EXCH/OU=X/CN=Bob", None, "bob@x.com"), "bob@x.com")
        self.assertIsNone(pi.smtp_address("/O=EXCH/CN=Bob", None))

    def test_decode_body(self):
        self.assertEqual(pi.decode_body("é".encode("cp1252"), 1252), "é")
        self.assertEqual(pi.decode_body("é".encode("utf-8"), 1252), "é")
        self.assertIsNone(pi.decode_body(None, None))


class Files(unittest.TestCase):
    def test_find_psts_recurses_and_sorts_largest_first(self):
        import os, tempfile
        with tempfile.TemporaryDirectory() as tmp:
            os.makedirs(os.path.join(tmp, "Laptop"))
            for rel, size in (("a.pst", 10), ("Laptop/b.PST", 50), ("Laptop/c.ost", 5), ("notes.txt", 99)):
                with open(os.path.join(tmp, rel), "wb") as fh:
                    fh.write(b"x" * size)
            found = pi.find_psts([tmp, os.path.join(tmp, "a.pst")])
            self.assertEqual([os.path.relpath(f, tmp) for f in found],
                             [os.path.join("Laptop", "b.PST"), "a.pst", os.path.join("Laptop", "c.ost")])

    def test_bak_files_only_if_real_pst(self):
        import os, tempfile
        with tempfile.TemporaryDirectory() as tmp:
            for rel, content in (("a.pst", b"!BDN" + b"x" * 30), ("Outlook.bak", b"!BDN" + b"x" * 20),
                                 ("settings.bak", b"not outlook"), ("old.BAK", b"!BDN")):
                with open(os.path.join(tmp, rel), "wb") as fh:
                    fh.write(content)
            names = lambda found: sorted(os.path.basename(f) for f in found)
            self.assertEqual(names(pi.find_psts([tmp])), ["Outlook.bak", "a.pst", "old.BAK"])
            self.assertEqual(names(pi.find_psts([tmp], ".bak")), ["Outlook.bak", "old.BAK"])
            self.assertEqual(names(pi.find_psts([tmp], "pst")), ["a.pst"])

    def test_safe_filename(self):
        self.assertEqual(pi.safe_filename('Re: "Q3" <plan>/v2?'), "Re_ _Q3_ _plan_v2_")
        self.assertEqual(pi.safe_filename(""), "no subject")
        self.assertEqual(len(pi.safe_filename("x" * 200)), 60)


if __name__ == "__main__":
    unittest.main()
