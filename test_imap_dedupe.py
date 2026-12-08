import types
import unittest

import imap_dedupe as d


def hdr(msgid=None, subject="Hi", frm="a@x.com", date="Mon, 1 Jan 2024 10:00:00 +0000"):
    lines = []
    if msgid:
        lines.append("Message-ID: <%s>" % msgid)
    lines += ["Date: " + date, "From: " + frm, "To: me@x.com", "Subject: " + subject]
    return ("\r\n".join(lines) + "\r\n\r\n").encode()


class FakeIMAP:
    """Minimal in-memory stand-in for imaplib.IMAP4 with one folder."""

    def __init__(self, messages, caps=("IMAP4REV1", "UIDPLUS", "MOVE")):
        self.msgs = dict(messages)  # uid -> (size, headers)
        self.capabilities = caps
        self.moved = {}

    def select(self, name, readonly=False):
        return "OK", [str(len(self.msgs)).encode()]

    def close(self):
        return "OK", []

    def expunge(self):
        return "OK", []

    def uid(self, cmd, *args):
        if cmd == "SEARCH":
            return "OK", [b" ".join(str(u).encode() for u in sorted(self.msgs))]
        if cmd == "FETCH":
            uids = [int(u) for u in args[0].split(",")]
            out = []
            for u in uids:
                size, h = self.msgs[u]
                out.append((b"%d (UID %d RFC822.SIZE %d BODY[HEADER.FIELDS (X)] {%d}" % (u, u, size, len(h)), h))
                out.append(b")")
            return "OK", out
        if cmd == "MOVE":
            for u in args[0].split(","):
                self.moved[int(u)] = self.msgs.pop(int(u))
            return "OK", []
        if cmd in ("STORE", "COPY", "EXPUNGE"):
            if cmd == "EXPUNGE":
                for u in args[0].split(","):
                    self.msgs.pop(int(u))
            return "OK", []
        raise AssertionError(cmd)


class Tests(unittest.TestCase):
    def test_find_duplicates_keeps_oldest(self):
        msgs = [(5, 100, hdr("a@x")), (2, 100, hdr("a@x")), (9, 100, hdr("a@x")), (3, 50, hdr("b@x"))]
        self.assertEqual(d.find_duplicates(msgs), [(2, [5, 9])])

    def test_size_mismatch_not_duplicate_unless_ignored(self):
        msgs = [(1, 100, hdr("a@x")), (2, 120, hdr("a@x"))]
        self.assertEqual(d.find_duplicates(msgs), [])
        self.assertEqual(d.find_duplicates(msgs, ignore_size=True), [(1, [2])])

    def test_messages_without_message_id_use_header_fingerprint(self):
        msgs = [(1, 10, hdr(subject="S")), (2, 10, hdr(subject="S")), (3, 10, hdr(subject="T"))]
        self.assertEqual(d.find_duplicates(msgs), [(1, [2])])

    def test_message_id_case_and_whitespace_insensitive(self):
        msgs = [(1, 10, b"Message-ID: <ABC@x>\r\n\r\n"), (2, 10, b"Message-ID:  <abc@x> \r\n\r\n")]
        self.assertEqual(d.find_duplicates(msgs), [(1, [2])])

    def test_empty_headers_never_match(self):
        self.assertEqual(d.find_duplicates([(1, 10, b"\r\n"), (2, 10, b"\r\n")]), [])

    def test_loose_match_ignores_message_id(self):
        def h(mid, date="Mon, 1 Jun 2015 10:00:12 -0500", to="Bob <bob@y.com>", subj="Lunch?"):
            return ("Message-ID: <%s>\r\nFrom: Erik <ERIK@x.us>\r\nTo: %s\r\nSubject: %s\r\nDate: %s\r\n\r\n"
                    % (mid, to, subj, date)).encode()
        msgs = [(1, 100, h("a@x")),
                (2, 120, h("b@x", date="Mon, 1 Jun 2015 15:00:40 +0000", to="bob@y.com")),  # same, other tz
                (3, 100, h("c@x", to="amy@z.com")),                                         # other recipient
                (4, 100, h("d@x", subj="RE: Lunch?")),                                      # a reply
                (5, 100, h("e@x", date="Mon, 1 Jun 2015 10:01:12 -0500")),                  # other minute
                (6, 100, b"Subject: no date or sender\r\n\r\n"),
                (7, 100, b"Subject: no date or sender\r\n\r\n")]
        self.assertEqual(d.find_duplicates(msgs), [(6, [7])])          # id mode: only the hdr-fallback pair
        self.assertEqual(d.find_duplicates(msgs, match="loose"), [(1, [2])])

    def test_parse_list_line(self):
        self.assertEqual(d.parse_list_line(b'(\\HasNoChildren) "/" "Sent Items"'),
                         (["\\HasNoChildren"], "Sent Items"))
        self.assertEqual(d.parse_list_line(b'(\\HasNoChildren) "." INBOX'), (["\\HasNoChildren"], "INBOX"))
        self.assertEqual(d.parse_list_line(b'(\\Noselect) "/" "[Gmail]"'), (["\\Noselect"], "[Gmail]"))

    def test_parse_size_flags(self):
        data = [b"1 (UID 1 RFC822.SIZE 2048 FLAGS (\\Seen))",
                b"2 (UID 2 RFC822.SIZE 100 FLAGS (\\Seen \\Deleted))",
                b"3 (UID 3 FLAGS () RFC822.SIZE 5)"]
        self.assertEqual(d.parse_size_flags(data), [(2048, False), (100, True), (5, False)])

    def test_human(self):
        self.assertEqual(d.human(500), "500 B")
        self.assertEqual(d.human(2048), "2.0 KB")
        self.assertEqual(d.human(3 * 1024 ** 3), "3.0 GB")

    def args(self, **kw):
        base = dict(delete=False, move_to=None, ignore_size=False, verbose=0, match="id")
        base.update(kw)
        return types.SimpleNamespace(**base)

    def sample(self):
        return {1: (100, hdr("a@x")), 2: (100, hdr("a@x")), 3: (100, hdr("b@x")), 4: (100, hdr("a@x"))}

    def test_dry_run_changes_nothing(self):
        conn = FakeIMAP(self.sample())
        n = d.process_folder(conn, "INBOX", self.args(), {"UIDPLUS", "MOVE"})
        self.assertEqual(n, 2)
        self.assertEqual(sorted(conn.msgs), [1, 2, 3, 4])

    def test_move(self):
        conn = FakeIMAP(self.sample())
        d.process_folder(conn, "INBOX", self.args(move_to="Duplicates"), {"UIDPLUS", "MOVE"})
        self.assertEqual(sorted(conn.msgs), [1, 3])
        self.assertEqual(sorted(conn.moved), [2, 4])

    def test_delete(self):
        conn = FakeIMAP(self.sample())
        d.process_folder(conn, "INBOX", self.args(delete=True), {"UIDPLUS"})
        self.assertEqual(sorted(conn.msgs), [1, 3])


if __name__ == "__main__":
    unittest.main()
