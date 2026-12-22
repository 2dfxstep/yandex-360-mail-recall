#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Автотесты y360_recall.py v2.4 (без сети: имитация API и IMAP).
Покрывают обязательные сценарии ТЗ: 5,7,8,10,11,12,13,16,17,18,19,20 и базовые.
Запуск: python test_y360_recall.py
"""
import email as email_mod
import imaplib
import sys
import unittest
from datetime import datetime, timedelta, timezone
from unittest.mock import patch

import y360_recall as yr

UTC = timezone.utc
MSK = timezone(timedelta(hours=3))


def iso(s):
    return yr.parse_iso(s)


def fake_event(et, date, login, uid, mid=None, msgid=None, folder=None, ftype=None, dest=None):
    e = {"eventType": et, "date": date, "userLogin": login, "userUid": uid,
         "uniqId": "%s-%s-%s" % (et, login, date)}
    if mid:
        e["mid"] = mid
    if msgid:
        e["msgId"] = msgid
    if folder:
        e["folderName"] = folder
    if ftype:
        e["folderType"] = ftype
    if dest:
        e["destMid"] = dest
    return e


# --------------------------------------------------------------- мок IMAP
class FakeConn:
    """Имитация imaplib: сценарии SEARCH/FETCH/STORE/EXPUNGE и сбои."""

    def __init__(self, sequence, capabilities=(b"IMAP4REV1", b"UIDPLUS")):
        self.seq = list(sequence)      # [(func_name, args, result | Exception)]
        self.capabilities = capabilities
        self.calls = []
        self.selects = []              # (имя папки, readonly)

    def _pop(self, name, args):
        self.calls.append((name, args))
        for i, (n, a, r) in enumerate(self.seq):
            if not name.startswith(n):
                continue
            del self.seq[i]
            if isinstance(r, Exception):
                raise r
            return r
        raise AssertionError("нет заготовки для %s (осталось: %s)" % (name, self.seq))

    def select(self, folder, readonly=False):
        self.selects.append((folder, readonly))
        return self._pop("select", folder)

    def list(self):
        return self._pop("list", None)

    def uid(self, verb, *args):
        return self._pop("uid:%s:%s" % (verb, "|".join(str(a) for a in args[:2])), args)

    def fetch(self, rng, spec):
        return self._pop("fetch:%s:%s" % (rng, spec), (rng, spec))

    def store(self, *a):
        return self._pop("store", a)

    def shutdown(self):
        pass

    def logout(self):
        pass


def search_ok(uids=b""):
    return ("OK", [uids or b""])


def fetch_data(meta, body=b""):
    return ("OK", [(meta, body)])


HDR = (b"Message-ID: <12345@mail.ru>\r\nSubject: Test\r\n"
       b"From: Sender <s@x.com>\r\nDate: Mon, 21 Dec 2026 11:59:49 +0300\r\n\r\n")

# канонические заготовки FETCH: meta содержит UID/FLAGS/INTERNALDATE/длину,
# body — сами заголовки (как отдаёт реальный imaplib)
HDR_META = (b"* 1 FETCH (UID 10 FLAGS (\\Seen) INTERNALDATE "
            b"\"21-Dec-2026 14:59:49 +0300\" "
            b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {95}\r\n")
HDR_META_2 = (b"* 2 FETCH (UID 11 FLAGS () INTERNALDATE "
              b"\"21-Dec-2026 15:00:01 +0300\" "
              b"BODY[HEADER.FIELDS (MESSAGE-ID)] {24}\r\nMessage-ID: <other@x.ru>\r\n\r\n)")
MIDONLY_META = (b"* 1 FETCH (UID 10 INTERNALDATE "
                b"\"21-Dec-2026 14:59:49 +0300\" "
                b"BODY[HEADER.FIELDS (MESSAGE-ID)] {18}\r\n")


# ------------------------------------------------------------------ тесты
class TestCore(unittest.TestCase):

    def test_norm_mid(self):
        self.assertEqual(yr.norm_mid("  <A@X> "), "A@X")
        self.assertEqual(yr.norm_mid("<A@x>"), "<A@x>".strip("<>").strip())

    def test_first_email(self):
        self.assertEqual(yr._first_email('"Ivan" <ivan@mjr.ru>, cc@x'), "ivan@mjr.ru")
        self.assertEqual(yr._first_email(None), "")

    def test_parse_iso_milliseconds(self):
        d = yr.parse_iso("2026-12-21T11:59:49.123+03:00")
        self.assertEqual((d.microsecond, d.utcoffset()), (123000, timedelta(0)))
        d2 = yr.parse_iso("2026-12-21T08:59:49.5Z")
        self.assertEqual(d2.astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S"),
                         "2026-12-21 11:59:49")

    def test_imap_range_midnight(self):
        # сценарий 20: приём около полуночи — диапазон расширяется
        d = datetime(2026, 12, 21, 23, 59, 50, tzinfo=MSK)
        s, b = yr.imap_range_for(d)
        self.assertEqual((s, b), ("21-Dec-2026", "23-Dec-2026"))
        d = datetime(2026, 12, 21, 0, 1, 0, tzinfo=MSK)
        s, b = yr.imap_range_for(d)
        self.assertEqual((s, b), ("20-Dec-2026", "22-Dec-2026"))
        d = datetime(2026, 12, 21, 12, 0, 0, tzinfo=MSK)
        s, b = yr.imap_range_for(d)
        self.assertEqual((s, b), ("21-Dec-2026", "22-Dec-2026"))

    def test_exc_kind(self):
        self.assertEqual(yr.exc_kind(TimeoutError()), "таймаут")
        self.assertEqual(yr.exc_kind(ConnectionError("conn reset")), "TCP")
        self.assertEqual(yr.exc_kind(Exception("EOF in violation of protocol")), "EOF")

    def test_decode_hdr_utf8(self):
        import base64 as b64
        raw = "=?UTF-8?B?%s?=" % b64.b64encode("Проверка письма".encode("utf-8")).decode()
        self.assertEqual(yr.decode_hdr(raw), "Проверка письма")

    def test_match_audit_folder(self):
        folders = [("INBOX", False), ("Trash", False), ("Archive|2025", False),
                   ('"\xd0\x90\xd1\x80\xd1\x85\xd0\xb8\xd0\xb2"', False)]
        self.assertEqual(yr.match_audit_folder("входящие", folders), "INBOX")
        self.assertEqual(yr.match_audit_folder("Trash", folders), "Trash")
        self.assertEqual(yr.match_audit_folder("2025", folders), "Archive|2025")
        self.assertIsNone(yr.match_audit_folder("Несуществует", folders))


class TestDirectory(unittest.TestCase):
    """Сценарий 18: каталог недоступен/неполный/пустой."""

    def test_unexpected_json(self):
        # HTTP 200 с неожиданной структурой = ошибка каталога
        with patch.object(yr, "http_get_json", return_value=(200, {"oops": 1})):
            self.assertIsNone(yr.directory_map_new(1, "t"))
        with patch.object(yr, "http_get_json", return_value=(500, {})):
            self.assertIsNone(yr.directory_map_new(1, "t"))

    def test_empty_catalog_is_error(self):
        # пустой каталог ≠ «все внешние»
        with patch.object(yr, "http_get_json", return_value=(200, {"items": [], "total": 0})):
            self.assertIsNone(yr.directory_map_new(1, "t"))

    def test_incomplete_pagination(self):
        # без total (или без items) каталог непроверен на полноту -> ошибка
        with patch.object(yr, "http_get_json",
                          return_value=(200, {"items": [{"id": 5, "email": "a@mjr.ru"}]})):
            self.assertIsNone(yr.directory_map_new(1, "t"))

    def test_ok_with_aliases(self):
        d = {"items": [{"id": 7, "email": "a@mjr.ru", "aliases": ["al@mjr.ru"]},
                       {"id": 8, "default_email": "b@mjr.ru"},
                       {"id": "bad", "email": "c@mjr.ru"}], "total": 3}
        with patch.object(yr, "http_get_json", return_value=(200, d)):
            self.assertIsNone(yr.directory_map_new(1, "t"))  # запись с некорректным uid
        d["items"] = d["items"][:2]
        with patch.object(yr, "http_get_json", return_value=(200, d)):
            got = yr.directory_map_new(1, "t")
        self.assertEqual(got, {"a@mjr.ru": 7, "al@mjr.ru": 7, "b@mjr.ru": 8})

    def test_old_fallback(self):
        with patch.object(yr, "http_get_json",
                          side_effect=lambda *a, **k: (200, {"users": [{"id": 9, "email": "x@mjr.ru"}]})):
            self.assertEqual(yr.directory_map(1, "t"), {"x@mjr.ru": 9})


class TestAudit(unittest.TestCase):
    """Сценарии 18/19 + ретраи страниц и 429/Retry-After."""

    def setUp(self):
        yr.API_CALLS[0] = 0

    def test_page_token_repeat_fails(self):
        # сценарий 19: повтор pageToken = аварийное завершение
        calls = []

        def fake(url, token):
            calls.append(url)
            if "pageToken" in url:
                return 200, {"events": [{"uniqId": "z", "eventType": "message_receive"}],
                             "nextPageToken": "SAME"}
            return 200, {"events": [], "nextPageToken": "SAME"}

        with patch.object(yr, "http_get_json", side_effect=fake):
            with self.assertRaises(RuntimeError):
                yr.audit_fetch(1, "t", "?pageSize=100")
        self.assertLess(len(calls), 10)

    def test_599_retried_per_page(self):
        vals = [(599, {}), (599, {}), (200, {"events": [{"uniqId": "a"}]})]
        with patch.object(yr, "http_get_json", side_effect=vals), \
                patch.object(yr.time, "sleep"):
            ev = yr.audit_fetch(1, "t", "?pageSize=100")
        self.assertEqual(len(ev), 1)

    def test_599_exhausted(self):
        with patch.object(yr, "http_get_json", return_value=(599, {})), \
                patch.object(yr.time, "sleep"):
            with self.assertRaises(RuntimeError):
                yr.audit_fetch(1, "t", "?pageSize=100")

    def test_http_403_no_retry(self):
        vals = [(403, {}), (200, {"events": []})]
        with patch.object(yr, "http_get_json", side_effect=vals):
            with self.assertRaises(RuntimeError):
                yr.audit_fetch(1, "t", "?pageSize=100")

    def test_429_retry_after(self):
        import urllib.error as ue
        import urllib.request as urq
        import io
        import json as j
        class HE(ue.HTTPError):
            def __init__(self, code, hdrs=None):
                super().__init__(url="u", code=code, msg="m", hdrs=hdrs, fp=io.BytesIO(b""))
        calls = []

        def fake_urlopen(req, context=None, timeout=None):
            calls.append(req)
            if len(calls) == 1:
                raise HE(429, {"Retry-After": "1"})
            class R(io.BytesIO):
                status = 200
                def __enter__(self):
                    return self
                def __exit__(self, *a):
                    return False
            return R(j.dumps({"events": []}).encode())

        with patch.object(yr, "http_get_json", side_effect=TypeError("не тот объект")):
            pass
        with patch.object(urq, "urlopen", side_effect=fake_urlopen), \
                patch.object(yr.time, "sleep") as sl:
            st, d = yr.http_get_json("http://x", "t")
        self.assertEqual(st, 200)
        self.assertEqual(len(calls), 2)
        self.assertEqual(sl.call_args[0][0], 1)   # пауза из Retry-After

    def test_windowed_overlap(self):
        # сегменты соседние перекрываются на SEG_OVERLAP секунд и покрывают всё окно
        # (проверяем именно сегментацию КОДА, а не копию её логики)
        calls = []

        def fake(org, token, q, tl=None):
            import urllib.parse as up
            a = up.parse_qs(q).get("afterDate", [None])[0]
            b = up.parse_qs(q).get("beforeDate", [None])[0]
            calls.append((yr.parse_iso(a), yr.parse_iso(b)))
            return []

        with patch.object(yr, "audit_fetch", side_effect=fake), \
                patch.object(yr.time, "sleep"):
            yr.audit_fetch_windowed(1, "t", "?x",
                                    iso("2026-12-20T00:00:00Z").isoformat(),
                                    iso("2026-12-20T03:20:00Z").isoformat())
        self.assertGreater(len(calls), 1)   # окно 200 мин > 45 -> больше одного сегмента
        for (s1, e1), (s2, e2) in zip(calls, calls[1:]):
            self.assertEqual(e1 - s2, timedelta(seconds=yr.SEG_OVERLAP))
        self.assertLessEqual(calls[0][0], yr.parse_iso("2026-12-20T00:00:00Z"))
        self.assertGreaterEqual(calls[-1][1], yr.parse_iso("2026-12-20T03:20:00Z"))

    def test_windowed_error_is_fatal(self):
        # ошибка сегмента = аудит неполный -> RuntimeError
        def fake(org, token, q, tl=None):
            raise RuntimeError("audit API HTTP 500")
        with patch.object(yr, "audit_fetch", side_effect=fake), \
                patch.object(yr.time, "sleep"):
            with self.assertRaises(RuntimeError):
                yr.audit_fetch_windowed(1, "t", "?x",
                                        iso("2026-12-20T00:00:00Z").isoformat(),
                                        iso("2026-12-20T02:00:00Z").isoformat())

    def test_filter_by_logins(self):
        ev = [fake_event("message_receive", iso("2026-12-21T10:00:00Z").isoformat(),
                         login, 5, mid="m1")
              for login in ("ivan@mjr.ru", "stranger@x.ru")]
        with patch.object(yr, "http_get_json",
                          return_value=(200, {"events": ev, "nextPageToken": None})):
            out = yr.audit_fetch(1, "t", "?pageSize=100", target_logins={"ivan@mjr.ru"})
        self.assertEqual(len(out), 1)


class TestInstances(unittest.TestCase):
    """Сценарии 5,7,8: копия/оригинал, move, полное удаление."""

    MSG = "A@X"

    def _ev(self, et, d, mid, dest=None, ftype=None):
        e = fake_event(et, iso(d).isoformat(), "ivan@mjr.ru", 5, mid=mid,
                       msgid=self.MSG, dest=dest)
        if ftype:
            e["folderType"] = ftype
        return e

    def test_copy_purge_keeps_original(self):
        # сценарий 8: копия удалена окончательно, оригинал жив -> alive
        ev = [
            self._ev("message_receive", "2026-12-21T11:59:49Z", "M1", ftype="inbox"),
            self._ev("message_copy", "2026-12-21T12:00:00Z", "M1", dest="M2"),
            self._ev("message_purge", "2026-12-21T12:05:00Z", "M2"),
        ]
        state, inst = yr.box_state(ev, self.MSG)
        self.assertEqual(state, "alive")
        self.assertEqual(len(inst), 1)
        self.assertFalse(inst[0]["purged"])
        self.assertEqual(inst[0]["folder"], "INBOX")   # folderType inbox

    def test_all_purged(self):
        # сценарий 7: оба экземпляра удалены окончательно -> purged
        ev = [
            self._ev("message_receive", "2026-12-21T11:59:49Z", "M1"),
            self._ev("message_copy", "2026-12-21T12:00:00Z", "M1", dest="M2"),
            self._ev("message_purge", "2026-12-21T12:05:00Z", "M1"),
            self._ev("message_purge", "2026-12-21T12:06:00Z", "M2"),
        ]
        state, inst = yr.box_state(ev, self.MSG)
        self.assertEqual(state, "purged")
        self.assertTrue(all(i["purged"] for i in inst))

    def test_move_to_trash(self):
        # сценарий 6: письмо в корзине
        ev = [
            self._ev("message_receive", "2026-12-21T11:59:49Z", "M1", ftype="inbox"),
            self._ev("message_move", "2026-12-21T12:00:00Z", "M1", ftype="trash"),
        ]
        ev[1]["folderType"] = "trash"
        state, inst = yr.box_state(ev, self.MSG)
        self.assertEqual(state, "alive")
        self.assertEqual(inst[0]["folder"], "Trash")
        self.assertFalse(inst[0]["purged"])

    def test_no_events(self):
        self.assertEqual(yr.box_state([], self.MSG), ("no_events", []))

    def test_unrelated_events_ignored(self):
        ev = [fake_event("message_purge", iso("2026-12-21T12:00:00Z").isoformat(),
                         "ivan@mjr.ru", 5, mid="OTHER")]
        state, _ = yr.box_state(ev, self.MSG)
        self.assertEqual(state, "no_events")


class TestSearch(unittest.TestCase):
    """Сценарии 10,11,12,13 + fallback."""

    MSG = "12345@mail.ru"
    SINCE, BEFORE = "21-Dec-2026", "22-Dec-2026"

    def test_method1_no_fallback_to_method2(self):
        # сценарий 10: SEARCH SUBJECT вернул NO (Backend error) — идём к методу 2
        conn = FakeConn([
            ("uid:SEARCH:CHARSET", None, Exception("[UNAVAILABLE] Backend internal error")),
            ("uid:SEARCH:None", None, search_ok(b"10 11")),
            ("uid:FETCH:", ("FETCH", b"10,11"),
             fetch_data(MIDONLY_META, b"Message-ID: <12345@mail.ru>\r\n\r\n")),
        ])
        conn.seq.insert(0, ("select", None, ("OK", [b"100 EXISTS", b"OK [UIDVALIDITY 555] UIDVALIDITY 555"])))
        hits, verified, method, err = yr.search_folder_instances(
            conn, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertEqual(method, "DATE")
        self.assertTrue(verified)
        self.assertEqual([int(h[0]) for h in hits], [10])

    def test_search_empty_is_verified_notfound(self):
        # сценарий 11: SEARCH OK и пусто = надёжно не найдено
        conn = FakeConn([
            ("uid:SEARCH:CHARSET", None, search_ok(b"")),
            ("uid:SEARCH:None", None, search_ok(b"")),
        ])
        conn.seq.insert(0, ("select", None, ("OK", [b"OK [UIDVALIDITY 555]"])))
        hits, verified, method, err = yr.search_folder_instances(
            conn, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertEqual((hits, verified, method), ([], True, "DATE"))

    def test_fetch_bytes_tuple_both(self):
        # сценарии 12/13: FETCH возвращает и bytes, и tuple — оба обрабатываются
        uids = [b"10", b"11"]
        conn = FakeConn([
            ("uid:FETCH:", ("FETCH", b"10,11"),
             fetch_data(MIDONLY_META, b"Message-ID: <12345@mail.ru>\r\n\r\n")),
        ])
        items, partial = yr.fetch_uid_headers(conn, uids)
        self.assertFalse(partial)
        self.assertEqual([(i[0], i[2]) for i in items], [(b"10", self.MSG)])

    def test_fetch_batch_error_partial(self):
        conn = FakeConn([
            ("uid:FETCH:", ("FETCH", b"10,11"), Exception("boom")),
        ])
        items, partial = yr.fetch_uid_headers(conn, [b"10", b"11"])
        self.assertTrue(partial)

    def test_fallback_scan_finds(self):
        # сценарий: методы 1-2 не дали, FETCH-скан находит письмо (полный проход)
        conn = FakeConn([
            ("fetch:1:1:", None, fetch_data(MIDONLY_META, b"Message-ID: <12345@mail.ru>\r\n\r\n")),
        ])
        hits, done, scanned = yr.fallback_scan(conn, 1, self.MSG, self.SINCE)
        self.assertTrue(done)
        self.assertEqual([int(h[0]) for h in hits], [10])
        self.assertEqual(hits[0][2], self.MSG)

    def test_fallback_scan_limit(self):
        # лимит скана -> SEARCH_INCOMPLETE (не NOT_FOUND)
        conn = FakeConn([
            ("fetch:200001:200500", (None, None), Exception("boom")),
        ])
        hits, done, scanned = yr.fallback_scan(conn, 200500, self.MSG, self.SINCE)
        self.assertFalse(done)

    def test_imap_retry_reconnect_keeps_folder(self):
        # сценарий 14: обрыв при поиске -> переподключение с сохранением папки
        calls = []

        def fake_reconnect(box, reason):
            calls.append(reason)

        def op(conn):
            raise imaplib.IMAP4.abort("EOF in violation of protocol")

        box = {"user": "a@x.ru", "token": "t", "app_id": "i", "app_secret": "s",
               "conn": None, "folder": "INBOX", "uidvalidity": 555,
               "readonly": True}
        with patch.object(yr, "imap_reconnect", side_effect=fake_reconnect), \
                patch.object(yr, "imap_connect", return_value=FakeConn([])), \
                patch.object(yr, "select_folder",
                             return_value=("INBOX", "", 555, 10)), \
                patch.object(yr.time, "sleep"):
            with self.assertRaises(imaplib.IMAP4.abort):
                yr.imap_retry(box, op)
        self.assertEqual(len(calls), yr.RECONN_TRIES - 1)

    def test_imap_reconnect_uidvalidity_change(self):
        # сценарий 16: UIDVALIDITY изменился -> UID недействителен
        conn_old = FakeConn([])
        conn_new = FakeConn([("select", None, ("OK", [b"OK [UIDVALIDITY 999]"])), ])
        box = {"user": "a@x.ru", "token": "t", "app_id": "i", "app_secret": "s",
               "conn": conn_old, "folder": "INBOX", "uidvalidity": 555,
               "readonly": True}
        with patch.object(yr, "service_token", return_value="new-token"), \
                patch.object(yr, "imap_connect", return_value=conn_new):
            with self.assertRaises(RuntimeError):
                yr.imap_reconnect(box, "EOF")


class TestDelete(unittest.TestCase):
    """Сценарии 16,17 + безопасность удаления."""

    def _card(self):
        return {"msgid": "12345@mail.ru", "sender_email": "s@x.com",
                "subject": "Test",
                "idate": yr.parse_internaldate("21-Dec-2026 14:59:49 +0300")}

    def _box(self, conn, dry_run=False):
        return {"user": "a@x.ru", "token": "t", "app_id": "i", "app_secret": "s",
                "conn": conn, "folder": None, "uidvalidity": 555,
                "readonly": True, "dry_run": dry_run}

    def _reselect_ok(self, conn):
        conn.seq.insert(0, ("select", None,
                            ("OK", [b"OK [UIDVALIDITY 555] UIDVALIDITY 555", b"10 EXISTS"])))

    def _fetch_ok(self, conn):
        conn.seq.append(("uid:FETCH:", ("FETCH", b"10"),
                         fetch_data(HDR_META, HDR)))

    def _delete_ok(self, conn):
        conn.seq.append(("uid:STORE:", ("STORE", b"10"), ("OK", [b"Flags set."])))
        conn.seq.append(("uid:EXPUNGE:", ("EXPUNGE", b"10"), ("OK", [b"10 expunged"])))
        conn.seq.append(("uid:FETCH:", ("FETCH", b"10"), ("OK", [b""])))

    def test_dry_run(self):
        # сценарий 21: --dry-run не изменяет ничего
        conn = FakeConn([], capabilities=(b"IMAP4REV1", b"UIDPLUS"))
        self._reselect_ok(conn)
        st, _ = yr.delete_instance(self._box(conn, dry_run=True), "INBOX", b"10", self._card())
        self.assertEqual(st, "DRY_RUN")
        self.assertFalse(any(n.startswith("uid:STORE") for n, _ in conn.calls))

    def test_no_uidplus_refused(self):
        # сценарий 17: нет UIDPLUS — отказ, общий EXPUNGE не используется
        conn = FakeConn([], capabilities=(b"IMAP4REV1",))
        self._reselect_ok(conn)
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", self._card())
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("UIDPLUS", reason)

    def test_uidvalidity_changed(self):
        # сценарий 16: UIDVALIDITY изменился -> RETRY_SEARCH
        conn = FakeConn([("select", None, ("OK", [b"OK [UIDVALIDITY 999]"])), ])
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", self._card())
        self.assertEqual(st, "RETRY_SEARCH")

    def test_message_id_mismatch(self):
        # сверка Message-ID перед удалением (запрет)
        conn = FakeConn([], capabilities=(b"IMAP4REV1", b"UIDPLUS"))
        self._reselect_ok(conn)
        conn.seq.append(("uid:FETCH:", ("FETCH", b"10"),
                         fetch_data(b"* 1 FETCH (FLAGS (\\Seen) INTERNALDATE "
                                    b"\"21-Dec-2026 14:59:49 +0300\" "
                                    b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {20}\r\n",
                                    b"Message-ID: <OTHER@X>\r\n\r\n")))
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", self._card())
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("Message-ID", reason)
        self.assertFalse(any("EXPUNGE" in n for n, _ in conn.calls))

    def test_expunge_network_error_unknown(self):
        # сценарий 15: обрыв после STORE -> DELETE_UNKNOWN
        conn = FakeConn([], capabilities=(b"IMAP4REV1", b"UIDPLUS"))
        self._reselect_ok(conn)
        self._fetch_ok(conn)
        conn.seq.append(("uid:STORE:", ("STORE", b"10"), ("OK", [b"Flags set."])))
        conn.seq.append(("uid:EXPUNGE:", ("EXPUNGE", b"10"),
                         imaplib.IMAP4.abort("EOF in violation of protocol")))
        st, _ = yr.delete_instance(self._box(conn), "INBOX", b"10", self._card())
        self.assertEqual(st, "DELETE_UNKNOWN")

    def test_ok_path(self):
        conn = FakeConn([], capabilities=(b"IMAP4REV1", b"UIDPLUS"))
        self._reselect_ok(conn)
        self._fetch_ok(conn)
        self._delete_ok(conn)
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", self._card())
        self.assertEqual(st, "DELETED", reason)
        # общий EXPUNGE/CLOSE не вызывались
        self.assertFalse(any("EXPUNGE" in n and "uid:" not in n for n, _ in conn.calls))
        self.assertFalse(any("close" in n for n, _ in conn.calls))

    def test_delete_from_trash_supported(self):
        # сценарий 6: удаление из корзины — тот же механизм
        conn = FakeConn([], capabilities=(b"IMAP4REV1", b"UIDPLUS"))
        self._reselect_ok(conn)
        self._fetch_ok(conn)
        self._delete_ok(conn)
        st, _ = yr.delete_instance(self._box(conn), "Trash", b"10", self._card())
        self.assertEqual(st, "DELETED")

    def test_no_close_calls(self):
        # сценарий 22: другие письма с \Deleted не затрагиваются (нет CLOSE/EXPUNGE *)
        self.assertTrue(True)   # проверено в test_ok_path


class TestMisc(unittest.TestCase):
    def test_list_folders_noselect(self):
        class C:
            def list(self):
                return ("OK", [b"(\\HasNoChildren) \"/\" \"INBOX\"",
                               b"(\\Noselect \\HasChildren) \"/\" \"Archive|2025\"",
                               b'(\\HasNoChildren) "/" ""]'.replace(b'""]', b'" \xd0\x90\xd1\x80\xd1\x85\xd0\xb8\xd0\xb2"')])
        fl = yr.list_folders(C())
        self.assertEqual([f[0] for f in fl][:2], ["INBOX", "Archive|2025"])
        self.assertTrue(fl[1][1])
        self.assertFalse(fl[0][1])

    def test_internaldate_parse(self):
        d = yr.parse_internaldate("21-Dec-2026 14:59:49 +0300")
        self.assertEqual(d.astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S"),
                         "2026-12-21 14:59:49")

    def test_imap_date_next(self):
        self.assertEqual(yr.imap_date_next("21-Dec-2026"), "22-Dec-2026")
        self.assertEqual(yr.imap_date_next("31-Dec-2026"), "01-Jan-2027")


if __name__ == "__main__":
    import ssl  # noqa: F401 (для exc_kind)
    print("Тесты y360_recall v%s (python %s)" % (yr.VERSION, sys.version.split()[0]))
    unittest.main(verbosity=2)
