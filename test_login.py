import imaplib
import io
import types
import unittest
from contextlib import redirect_stdout
from unittest import mock

import imap_dedupe as dd


class FakeSock:
    def settimeout(self, t):
        pass


class FakeConn:
    opened = 0

    def __init__(self, *a, **kw):
        FakeConn.opened += 1
        self.sock = FakeSock()

    def login(self, user, pw):
        if pw != "right":
            raise imaplib.IMAP4.error(b"[AUTHENTICATIONFAILED] Authentication failed.")
        return "OK", [b"Logged in"]

    def logout(self):
        return "BYE", []


def args():
    return types.SimpleNamespace(host="h", port=None, starttls=False, timeout=5, user="me@x")


class Login(unittest.TestCase):
    def setUp(self):
        FakeConn.opened = 0
        self.p = [mock.patch.object(dd.imaplib, "IMAP4_SSL", FakeConn),
                  mock.patch.dict(dd.os.environ, {}, clear=False)]
        for x in self.p:
            x.start()
        dd.os.environ.pop("IMAP_PASSWORD", None)

    def tearDown(self):
        for x in self.p:
            x.stop()

    def run_connect(self, typed, a=None):
        a = a or args()
        out = io.StringIO()
        with mock.patch.object(dd.getpass, "getpass", side_effect=typed) as gp, redirect_stdout(out):
            try:
                conn = dd.connect(a)
                result = ("ok", conn)
            except SystemExit as e:
                result = ("exit", str(e))
        return result, gp.call_count, out.getvalue(), a

    def test_right_first_time(self):
        (kind, _), asked, _, a = self.run_connect(["right"])
        self.assertEqual((kind, asked, a.password), ("ok", 1, "right"))

    def test_typo_then_right(self):
        (kind, _), asked, out, a = self.run_connect(["wrnog", "right"])
        self.assertEqual((kind, asked, a.password), ("ok", 2, "right"))
        self.assertIn("2 attempts left", out)
        self.assertEqual(FakeConn.opened, 2)  # fresh connection per attempt

    def test_three_wrong_gives_up(self):
        (kind, msg), asked, out, _ = self.run_connect(["a", "b", "c", "right"])
        self.assertEqual((kind, asked), ("exit", 3))
        self.assertIn("giving up", msg)
        self.assertIn("1 attempt left", out)

    def test_wrong_env_password_not_retried(self):
        dd.os.environ["IMAP_PASSWORD"] = "nope"
        (kind, msg), asked, _, _ = self.run_connect(["right"])
        self.assertEqual((kind, asked), ("exit", 0))
        self.assertIn("Login failed", msg)

    def test_remembered_password_reused_on_reconnect(self):
        a = args()
        self.run_connect(["right"], a)
        (kind, _), asked, _, _ = self.run_connect([], a)
        self.assertEqual((kind, asked), ("ok", 0))

    def test_pst_import_checks_password_before_reading(self):
        import pst_import as pi
        order = []
        with mock.patch.object(pi.dd, "connect", side_effect=lambda a: order.append("login") or FakeConn()), \
             mock.patch.object(pi, "find_psts", side_effect=lambda *a: order.append("read") or []), \
             redirect_stdout(io.StringIO()):
            with self.assertRaises(SystemExit):
                pi.main(["--user", "me@x", "somewhere"])
        self.assertEqual(order, ["login", "read"])


if __name__ == "__main__":
    unittest.main()
