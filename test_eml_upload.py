import datetime
import os
import tempfile
import unittest

import eml_upload as eu
import pst_import as pi
from test_pst_import import data


class EmlRoundTrip(unittest.TestCase):
    def test_export_then_read(self):
        with tempfile.TemporaryDirectory() as tmp:
            d1 = data(read=False, subject="Q3: plan?")
            d2 = data(message_id="<two@x>", subject="Two")
            for i, d in enumerate((d1, d2), 1):
                pi.export_eml(tmp, ["Inbox", "Clients"], i, d, pi.to_bytes(pi.build_mime(d)))
            [(parts, paths)] = list(eu.scan(tmp))
            self.assertEqual(parts, ("Inbox", "Clients"))
            self.assertEqual([os.path.basename(p) for p in paths],
                             ["2020-05-01 000001 Q3_ plan_ [unread].eml", "2020-05-01 000002 Two.eml"])
            raw, msgid, when, seen = eu.read_eml(paths[0])
            self.assertEqual((msgid, seen), ("<abc@example.com>", False))
            self.assertEqual(when, datetime.datetime(2020, 5, 1, 12, 0, tzinfo=datetime.timezone.utc))
            self.assertTrue(eu.read_eml(paths[1])[3])

    def test_eml_without_message_id_or_date(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "x.eml")
            with open(path, "wb") as fh:
                fh.write(b"Subject: hi\r\n\r\nbody")
            raw, msgid, when, seen = eu.read_eml(path)
            self.assertTrue(msgid.startswith("sha1:"))
            self.assertIsNotNone(when.tzinfo)
            self.assertEqual(list(eu.scan(tmp))[0][0], ())


if __name__ == "__main__":
    unittest.main()
