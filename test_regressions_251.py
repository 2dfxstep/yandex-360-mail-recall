"""Регрессии на дефекты, пропущенные исходными 53 тестами."""
import io
import unittest
from unittest import mock
from datetime import datetime, timezone
import y360_recall as Y
import testimap as D
from test_y360_recall import FakeIMAP, L, mkrec, instance, mk_card, ev, MSGID, ORG, TOK, ENV, ANCHOR_DT
import test_y360_recall as base_tests


class Regression(unittest.TestCase):
    def test_real_main_dry_run_records_from_collect(self):
        dmap, dcanon = base_tests.TestCollectRecipients._dmaps(self)
        recv = ev("2026-12-01T09:30:00Z", uid=1001)
        fake = FakeIMAP({"INBOX": {"90001": L("90001")}})
        orig_select = fake.select
        modes = []
        def select(folder, readonly=False):
            modes.append(readonly)
            return orig_select(folder, readonly)
        fake.select = select
        with mock.patch.object(Y, "load_env", return_value={**ENV, "Y360_AUDIT_TOKEN": TOK, "Y360_ORG": ORG}), \
             mock.patch.object(Y, "directory_map", return_value=(dmap, dcanon)), \
             mock.patch.object(Y, "audit_query", return_value=[recv]), \
             mock.patch.object(Y, "connect_box", return_value={"conn": fake, "user": "a@example.com", "env": ENV}), \
             mock.patch.object(Y, "extended_audit", side_effect=AssertionError("лишний расширенный аудит")), \
             mock.patch("sys.stdout", new_callable=io.StringIO) as out:
            rc = Y.main(["--from", "spam@example.com", "--start", "2026-12-01 12:29",
                         "--end", "2026-12-01 12:31", "--subject", "Тестовое", "--dry-run", "--yes"])
        self.assertEqual(rc, 0)
        self.assertIn(Y.R_FOUND_DRY, out.getvalue())
        self.assertIn("ПРЕДВАРИТЕЛЬНАЯ СТАТИСТИКА", out.getvalue())
        self.assertIn("ИТОГОВАЯ СТАТИСТИКА", out.getvalue())
        self.assertTrue(modes and all(modes))
        self.assertFalse(fake.stored or fake.expunged)

    def test_empty_nonempty_folder_scan_incomplete(self):
        c = FakeIMAP({"INBOX": {"8": L(8)}})
        c.select("INBOX")
        with mock.patch.object(c, "fetch", return_value=("OK", [None])):
            hits, done, _, _ = Y.fallback_scan(c, 1, MSGID, "01-Dec-2026")
        self.assertFalse(done)
        self.assertFalse(hits)

    def test_partial_uid_fetch_even_with_one_valid_record(self):
        c = FakeIMAP({"INBOX": {"8": L(8)}})
        c.select("INBOX")
        items, partial = Y.fetch_detail(c, ["8", "99"])
        self.assertEqual([it["uid"] for it in items], ["8"])
        self.assertTrue(partial)

    def test_tail_uses_seq_and_returns_actual_flags(self):
        c = FakeIMAP({"INBOX": {"90001": L("90001")}})
        c.select("INBOX")
        hits, done, count, _ = Y.fallback_scan(c, 1, MSGID, "01-Dec-2026")
        self.assertTrue(done)
        self.assertEqual(count, 1)
        self.assertEqual(hits[0]["uid"], "90001")
        self.assertIn(r"\Seen", hits[0]["flags"])
        self.assertEqual(hits[0]["subject"], "Тестовое письмо")
        summary, _ = D.chk_fetch_tail(c, "INBOX", 100)
        self.assertIn("1/1", summary)

    def test_unknown_original_uv_does_not_store(self):
        c = FakeIMAP({"INBOX": {"8": L(8)}})
        st, _ = Y.delete_instance(c, "INBOX", "8", None, mk_card(), False)
        self.assertEqual(st, "DELETE_FAILED")
        self.assertFalse(c.stored)

    def test_dry_run_never_selects_write_even_without_uidplus(self):
        c = FakeIMAP({"INBOX": {"8": L(8)}}, caps=(), uv_given=False)
        with mock.patch.object(c, "select", side_effect=AssertionError("dry-run SELECT")):
            st, _ = Y.delete_instance(c, "INBOX", "8", None, mk_card(), True)
        self.assertEqual(st, "DRY_RUN")

    def test_wrong_uid_in_response_rejected(self):
        c = FakeIMAP({"INBOX": {"8": L(8), "9": L(9)}})
        c.select("INBOX")
        remote = c.uid("FETCH", "9", Y.FETCH_SPEC)
        with mock.patch.object(c, "uid", return_value=remote):
            st, _ = Y.delete_instance(c, "INBOX", "8", c.uv, mk_card(), False)
        self.assertEqual(st, "DELETE_FAILED")

    def test_one_purge_one_remaining_is_not_purged(self):
        r = mkrec("a@example.com", "1001", [instance("m1", purged=True), instance("m2")])
        self.assertEqual(Y.finish_box(r), Y.R_NOT_FOUND)

    def test_deferred_audit_after_all_imap(self):
        first = mkrec("archive@example.com", "1001", [instance()])
        second = mkrec("a@example.com", "1002", [instance()])
        calls = []
        def process(rec, *a, **kw):
            self.assertTrue(kw["defer_audit"])
            calls.append(("imap", rec["email"]))
            rec["t0"] = Y.time.time()
            if rec is second:
                rec["hits"] = [{"res": Y.R_FOUND_DRY}]
                return Y.R_FOUND_DRY
            rec["imap_err"] = "EOF"
            return Y.R_IMAP_ERR
        def resolve(rec, *a):
            calls.append(("audit", rec["email"]))
        with mock.patch.object(Y, "process_box", side_effect=process), mock.patch.object(Y, "resolve_box", side_effect=resolve):
            Y.imap_stage({"1001": first, "1002": second}, ORG, TOK,
                         {"Y360_RECALL_DEFER_EMAILS": "archive@example.com"}, MSGID, "spam@example.com",
                         "Тестовое письмо", ANCHOR_DT, True, True)
        self.assertEqual(calls, [("imap", second["email"]), ("imap", first["email"]), ("audit", first["email"])])

    def test_date_search_no_match_does_not_scan_large_folder(self):
        c = FakeIMAP({"INBOX": {"8": L(8, msgid="other@example.org")}})
        with mock.patch.object(c, "fetch", side_effect=AssertionError("лишний FETCH хвоста")):
            hits, complete, _, _ = Y.search_folder_instances(c, "INBOX", MSGID, "01-Dec-2026", "02-Dec-2026", "Тестовое")
        self.assertTrue(complete)
        self.assertFalse(hits)

    def test_extended_audit_latest_unseen(self):
        r = mkrec("a@example.com", "1001", [instance()])
        events = [ev("2026-12-01T09:30:00Z"),
                  ev("2026-12-01T09:31:00Z", etype="message_seen"),
                  ev("2026-12-01T09:32:00Z", etype="message_unseen")]
        with mock.patch.object(Y, "audit_query", return_value=events):
            Y.extended_audit(r, ORG, TOK, MSGID, ANCHOR_DT)
        self.assertFalse(r["seen_mids"])
        self.assertEqual(r["unseen_mids"], {"M1"})

    def test_local_alias_and_contact(self):
        got, canon = {}, {}
        Y._dir_item_to_users({"id": 1001, "email": "a@example.com", "aliases": ["a2"],
                              "contacts": [{"type": "email", "alias": True, "value": "a3@example.com"}]}, got, canon)
        self.assertEqual(got["a2@example.com"], "1001")
        self.assertEqual(got["a3@example.com"], "1001")

    def test_skip_alias_via_uid(self):
        dmap, dcanon = base_tests.TestCollectRecipients._dmaps(self)
        recv = ev("2026-12-01T09:30:00Z", uid=1001)
        with mock.patch.object(Y, "audit_query", return_value=[recv]):
            recs, ext, skip = Y.collect_recipients(ORG, TOK, recv, {}, MSGID, ANCHOR_DT,
                                                  "spam@example.com", None, dmap, dcanon,
                                                  {"a1@example.com"}, {"1001"})
        self.assertFalse(recs)
        self.assertEqual(skip, ["a@example.com"])

    def test_sandboxed_deletion_expunges_only_requested_uid(self):
        c = FakeIMAP({"INBOX": {"8": L(8), "9": L(9, msgid="different@example.org", flags=r"\Deleted")}})
        st, _ = Y.delete_instance(c, "INBOX", "8", c.uv, mk_card(), False)
        self.assertEqual(st, "DELETED")
        self.assertIn("9", c.folders["INBOX"])
        self.assertEqual(c.expunged, [("INBOX", "8")])


if __name__ == "__main__":
    unittest.main()
