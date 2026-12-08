import imaplib
import io
import os
import tempfile
import unittest
from contextlib import redirect_stdout
from unittest import mock

import eml_upload as eu
import pst_import as pi


class Mailbox:
    """Server-side state shared by all connections."""
    def __init__(self):
        self.boxes = {"INBOX": [], "Sent": []}
        self.connections = 0


class FlakyConn:
    """A connection that dies after `life` commands, like a server dropping an idle/flaky link."""
    def __init__(self, mb, life):
        self.mb, self.life = mb, life
        mb.connections += 1

    def _tick(self):
        self.life -= 1
        if self.life < 0:
            raise imaplib.IMAP4.abort("socket error: EOF occurred in violation of protocol")

    def list(self):
        self._tick()
        return "OK", [('(\\HasNoChildren) "/" "%s"' % b).encode() for b in self.mb.boxes]

    def select(self, name, readonly=False):
        self._tick()
        self.cur = name.strip('"')
        return "OK", [b"0"]

    def uid(self, cmd, *a):
        self._tick()
        if cmd == "SEARCH":
            return "OK", [b""]

    def close(self):
        pass

    def noop(self):
        self._tick()
        return "OK", []

    def create(self, name):
        self._tick()
        self.mb.boxes.setdefault(name.strip('"'), [])
        return "OK", []

    def subscribe(self, name):
        self._tick()
        return "OK", []

    def append(self, box, flags, date, raw):
        self._tick()
        self.mb.boxes[box.strip('"')].append(raw)
        return "OK", []

    def logout(self):
        pass


class Reconnect(unittest.TestCase):
    def test_upload_survives_dropped_connections(self):
        mb = Mailbox()
        lives = iter([6, 3, 4, 100])  # 1st dies at the "Continue?" check, 2nd/3rd die mid-upload

        with tempfile.TemporaryDirectory() as tmp:
            for i in range(6):
                folder = os.path.join(tmp, "Archive" if i % 2 else "Inbox")
                os.makedirs(folder, exist_ok=True)
                with open(os.path.join(folder, "%d.eml" % i), "wb") as fh:
                    fh.write(b"Message-ID: <m%d@x>\r\nDate: Mon, 1 Jun 2015 10:00:00 +0000\r\n\r\nbody" % i)
            with mock.patch.object(pi.dd, "connect", side_effect=lambda *a, **k: FlakyConn(mb, next(lives))), \
                 mock.patch.object(pi.time, "sleep"), redirect_stdout(io.StringIO()) as out:
                rc = eu.main(["--user", "x@y", "--target", "INBOX/Other", "--name", "Arch",
                              "--upload", "--yes", tmp])
        self.assertEqual(rc, 0)
        uploaded = sum(len(v) for k, v in mb.boxes.items() if k.startswith("INBOX/Other/Arch"))
        self.assertEqual(uploaded, 6, out.getvalue())
        self.assertGreaterEqual(mb.connections, 3)
        self.assertIn("reconnecting", out.getvalue())
        self.assertIn("6 emails uploaded", out.getvalue())


if __name__ == "__main__":
    unittest.main()
