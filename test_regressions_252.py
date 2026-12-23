"""Проверки публичной конфигурации и компактного отчёта."""
import io
import tempfile
import unittest
from unittest import mock
from pathlib import Path
import y360_recall as Y
import testimap as D
import test_y360_recall as T

ARGS = ["--from", "spam@example.com", "--start", "2026-12-01 12:29",
        "--end", "2026-12-01 12:31", "--subject", "Тестовое", "--dry-run", "--yes"]


class PublicConfigTests(unittest.TestCase):
    def run_flow(self, extra=None, folders=None, error=None):
        dmap, dcanon = T.TestCollectRecipients._dmaps(self)
        recv = T.ev("2026-12-01T09:30:00Z", uid=1001)
        fake = T.FakeIMAP(folders if folders is not None else {"INBOX": {"123": T.L(123)}})
        env = {**T.ENV, "Y360_ORG": T.ORG, "Y360_AUDIT_TOKEN": T.TOK, **(extra or {})}
        with tempfile.TemporaryDirectory() as temp, \
             mock.patch.object(Y, "_LOG_PATH", [str(Path(temp) / "process_log.txt")]), \
             mock.patch.object(Y, "load_env", return_value=env), \
             mock.patch.object(Y, "directory_map", return_value=(dmap, dcanon)) as directory, \
             mock.patch.object(Y, "audit_query", return_value=[recv]) as audit, \
             mock.patch.object(Y, "connect_box", return_value={"conn": fake, "user": "a@example.com", "env": env}, side_effect=error), \
             mock.patch("sys.stdout", new_callable=io.StringIO) as out:
            rc = Y.main(ARGS)
            return rc, out.getvalue(), Path(temp, "process_log.txt").read_text(encoding="utf-8"), directory.call_args, audit.call_args_list

    def test_separate_directory_token(self):
        rc, _, _, directory, audit = self.run_flow({"Y360_DIRECTORY_TOKEN": "directory-only"})
        self.assertEqual(rc, 0)
        self.assertEqual(directory.args, (T.ORG, "directory-only"))
        self.assertTrue(all(call.args[1] == T.TOK for call in audit))

    def test_empty_directory_token_falls_back_to_audit(self):
        rc, _, _, directory, _ = self.run_flow({"Y360_DIRECTORY_TOKEN": "   "})
        self.assertEqual(rc, 0)
        self.assertEqual(directory.args, (T.ORG, T.TOK))

    def test_no_org_no_api_calls(self):
        with mock.patch.object(Y, "load_env", return_value={"Y360_AUDIT_TOKEN": T.TOK}), \
             mock.patch.object(Y, "directory_map") as directory, \
             mock.patch.object(Y, "audit_query") as audit:
            self.assertEqual(Y.main(ARGS), 1)
        directory.assert_not_called()
        audit.assert_not_called()

    def test_quiet_console_keeps_technical_log(self):
        rc, console, logfile, _, _ = self.run_flow({"Y360_RECALL_SKIP_EMAILS": "unrelated@example.com"})
        self.assertEqual(rc, 0)
        for text in ("EXAMINE", "SEARCH по дате", "UIDVALIDITY", "DRY_RUN", "Готово.", "unrelated@example.com", "Исключённых: 0"):
            self.assertNotIn(text, console)
        self.assertEqual(console.count("Message-ID:"), 1)
        for text in ("EXAMINE", "SEARCH по дате", "UIDVALIDITY", "unrelated@example.com"):
            self.assertIn(text, logfile)
        self.assertIn("ПРЕДВАРИТЕЛЬНАЯ СТАТИСТИКА", console)
        self.assertIn("ИТОГОВАЯ СТАТИСТИКА", console)
        rows = [line for line in console.splitlines() if line.startswith("|")]
        self.assertEqual(len(rows), 4)
        self.assertEqual(len(rows[0]), len(rows[1]))
        self.assertEqual(len(rows[2]), len(rows[3]))

    def test_actual_skipped_recipient_visible(self):
        rc, console, _, _, _ = self.run_flow({"Y360_RECALL_SKIP_EMAILS": "a@example.com"})
        self.assertEqual(rc, 0)
        self.assertIn(Y.R_SKIPPED, console)
        self.assertIn("Исключённых: 1", console)

    def test_no_message_summary_before_audit(self):
        rc, console, logfile, _, _ = self.run_flow(folders={"INBOX": {}, "Trash": {}, "Spam": {}})
        self.assertEqual(rc, 2)
        self.assertIn("Проверено папок: 3; письмо в проверенном диапазоне не найдено", console)
        self.assertIn("Проведу диагностику", console)
        self.assertIn("EXAMINE", logfile)
        self.assertNotIn("EXAMINE", console)

    def test_imap_failure_not_reported_as_absence(self):
        rc, console, _, _, _ = self.run_flow(error=TimeoutError("timeout"))
        self.assertEqual(rc, 2)
        self.assertIn("поиск неполный", console)
        self.assertNotIn("письмо в проверенном диапазоне не найдено", console)

    def test_russian_statuses(self):
        self.assertEqual(Y.DELETE_LABELS["ALREADY_PURGED"], Y.R_PURGED)
        self.assertEqual(Y.DELETE_LABELS["SEARCH_FAILED"], Y.R_INCOMPLETE)
        self.assertEqual(D.OK, "Успешно")
        self.assertEqual(D.TIMEOUT, "Таймаут")


if __name__ == "__main__":
    unittest.main()
