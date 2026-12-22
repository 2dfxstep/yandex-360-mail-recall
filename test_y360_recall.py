#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Автотесты y360_recall.py v2.4.1 (без сети: имитация API и IMAP).
Имитаторы соответствуют реальным контрактам API и imaplib:
 - Directory/Audit: UID строкой или int — нормализация norm_uid;
 - imaplib.select() -> ('OK', [b'35']) — EXISTS в результате;
 - UIDVALIDITY — отдельный untagged-ответ через conn.response('UIDVALIDITY');
 - FETCH возвращает bytes/tuple и литералы в теле.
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
    """Имитация imaplib: сценарии SELECT/response/SEARCH/FETCH/STORE/EXPUNGE.

    Контракт как у реального imaplib:
      select(folder) -> ('OK', [b'35']) — 35 = EXISTS в результате select;
      response('UIDVALIDITY') -> ('UIDVALIDITY', [b'555']) — отдельный ответ.
    """

    def __init__(self, sequence, capabilities=(b"IMAP4REV1", b"UIDPLUS")):
        self.seq = list(sequence)      # [(name_prefix, args_check, result | Exception)]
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

    def response(self, code):
        return self._pop("response:%s" % code, code)

    def list(self):
        return self._pop("list", None)

    def uid(self, verb, *args):
        parts = [a.decode("ascii", "replace") if isinstance(a, (bytes, bytearray))
                 else str(a) for a in args[:2]]
        return self._pop("uid:%s:%s" % (verb, "|".join(parts)), args)

    def fetch(self, rng, spec):
        return self._pop("fetch:%s:%s" % (rng, spec), (rng, spec))

    def store(self, *a):
        return self._pop("store", a)

    def close(self):
        return self._pop("close", None)

    def shutdown(self):
        pass

    def logout(self):
        pass


def sel_seq(exists=b"35", uv=b"555"):
    """Заготовки SELECT+response по реальному контракту imaplib."""
    return [("select", None, ("OK", [exists])),
            ("response:UIDVALIDITY", None, ("UIDVALIDITY", [uv]))]


def sel_ok_no_uv(exists=b"35"):
    return [("select", None, ("OK", [exists])),
            ("response:UIDVALIDITY", None, ("OK", [None]))]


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
OTHER_META = (b"* 1 FETCH (UID 10 INTERNALDATE "
              b"\"21-Dec-2026 14:59:49 +0300\" "
              b"BODY[HEADER.FIELDS (MESSAGE-ID)] {23}\r\nMessage-ID: <other@x.ru>\r\n\r\n")


# ------------------------------------------------------------------ тесты
class TestCore(unittest.TestCase):

    def test_norm_mid(self):
        self.assertEqual(yr.norm_mid("  <A@X> "), "A@X")
        self.assertEqual(yr.norm_mid("<A@x>"), "<A@x>".strip("<>").strip())

    def test_first_email(self):
        self.assertEqual(yr._first_email('"Ivan" <ivan@mjr.ru>, cc@x'), "ivan@mjr.ru")
        self.assertEqual(yr._first_email(None), "")

    def test_norm_uid(self):
        # строка и int приводятся к единой строке цифр
        self.assertEqual(yr.norm_uid("888"), "888")
        self.assertEqual(yr.norm_uid(888), "888")
        self.assertEqual(yr.norm_uid("0888"), "888")
        self.assertEqual(yr.norm_uid(" 888 "), "888")
        self.assertIsNone(yr.norm_uid(None))
        self.assertIsNone(yr.norm_uid(""))
        self.assertIsNone(yr.norm_uid("abc"))
        self.assertIsNone(yr.norm_uid(0))
        self.assertIsNone(yr.norm_uid(True))

    def test_parse_iso_milliseconds(self):
        d = yr.parse_iso("2026-12-21T11:59:49.123+03:00")
        self.assertEqual((d.microsecond, d.utcoffset()), (123000, timedelta(0)))
        d2 = yr.parse_iso("2026-12-21T08:59:49.5Z")
        self.assertEqual(d2.astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S"),
                         "2026-12-21 11:59:49")

    def test_imap_range_midnight(self):
        # письмо около полуночи — диапазон расширяется на соседний день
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

    def test_day_span(self):
        # резервный скан должен покрывать весь диапазон дат, включая соседние дни
        self.assertEqual(yr.day_span("21-Dec-2026", "22-Dec-2026"), ["21-Dec-2026"])
        self.assertEqual(yr.day_span("21-Dec-2026", "23-Dec-2026"),
                         ["21-Dec-2026", "22-Dec-2026"])
        self.assertEqual(yr.day_span("31-Dec-2026", "03-Jan-2027"),
                         ["31-Dec-2026", "01-Jan-2027", "02-Jan-2027"])
        self.assertEqual(yr.day_span("21-Dec-2026"), ["21-Dec-2026"])
        self.assertEqual(yr.day_span("мусор", None), [])


class TestDirectory(unittest.TestCase):
    """Каталог: недоступен/неполный/пустой/дубли страниц/алиасы/UID."""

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

    def test_empty_page_below_total(self):
        # пустая страница при offset < total: пагинация неполная, а не бесконечный повтор
        with patch.object(yr, "http_get_json",
                          return_value=(200, {"items": [], "total": 5})):
            self.assertIsNone(yr.directory_map_new(1, "t"))

    def test_duplicate_pages_detected(self):
        # повтор пользователя на следующей странице = дублирование страниц -> ошибка
        pages = [
            (200, {"items": [{"id": 1, "email": "a@mjr.ru"}], "total": 2}),
            (200, {"items": [{"id": 1, "email": "a@mjr.ru"}], "total": 2}),
        ]
        with patch.object(yr, "http_get_json", side_effect=pages):
            self.assertIsNone(yr.directory_map_new(1, "t"))

    def test_ok_with_aliases(self):
        d = {"items": [{"id": 7, "email": "a@mjr.ru", "aliases": ["al@mjr.ru"]},
                       {"id": 8, "default_email": "b@mjr.ru"},
                       {"id": "bad", "email": "c@mjr.ru"}], "total": 2}
        with patch.object(yr, "http_get_json", return_value=(200, d)):
            self.assertIsNone(yr.directory_map_new(1, "t"))  # запись с некорректным uid
        d["items"] = d["items"][:2]
        with patch.object(yr, "http_get_json", return_value=(200, d)):
            got, canon = yr.directory_map_new(1, "t")
        # uid строкой; алиасы и основной адрес -> один uid; канонический адрес — 1-й основной
        self.assertEqual(got, {"a@mjr.ru": "7", "al@mjr.ru": "7", "b@mjr.ru": "8"})
        self.assertEqual(canon, {"7": "a@mjr.ru", "8": "b@mjr.ru"})

    def test_uid_int_and_string_are_same_user(self):
        # Directory вернул id=888 (integer), аудит — userUid="888" (string): один uid
        d = {"items": [{"id": 888, "email": "u888@example.com"}], "total": 1}
        with patch.object(yr, "http_get_json", return_value=(200, d)):
            got, canon = yr.directory_map_new(1, "t")
        self.assertEqual(got["u888@example.com"], yr.norm_uid("888"))
        self.assertEqual(got["u888@example.com"], "888")

    def test_old_fallback(self):
        with patch.object(yr, "http_get_json",
                          side_effect=lambda *a, **k: (200, {"users": [{"id": 9, "email": "x@mjr.ru"}]})):
            got, canon = yr.directory_map(1, "t")
        self.assertEqual(got, {"x@mjr.ru": "9"})
        self.assertEqual(canon, {"9": "x@mjr.ru"})


class TestAudit(unittest.TestCase):
    """Пагинация, ретраи страниц, 429/Retry-After, фильтр по uid."""

    def setUp(self):
        yr.API_CALLS[0] = 0

    def test_page_token_repeat_fails(self):
        # повтор pageToken = аварийное завершение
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

        with patch.object(urq, "urlopen", side_effect=fake_urlopen), \
                patch.object(yr.time, "sleep") as sl:
            st, d = yr.http_get_json("http://x", "t")
        self.assertEqual(st, 200)
        self.assertEqual(len(calls), 2)
        self.assertEqual(sl.call_args[0][0], 1)   # пауза из Retry-After

    def test_windowed_overlap(self):
        # сегменты соседние перекрываются на SEG_OVERLAP секунд и покрывают всё окно
        calls = []

        def fake(org, token, q, tu=None):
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
        def fake(org, token, q, tu=None):
            raise RuntimeError("audit API HTTP 500")
        with patch.object(yr, "audit_fetch", side_effect=fake), \
                patch.object(yr.time, "sleep"):
            with self.assertRaises(RuntimeError):
                yr.audit_fetch_windowed(1, "t", "?x",
                                        iso("2026-12-20T00:00:00Z").isoformat(),
                                        iso("2026-12-20T02:00:00Z").isoformat())

    def test_filter_by_uids(self):
        # фильтр по нормализованному userUid (строка и int приводятся к одному виду)
        ev = [fake_event("message_receive", iso("2026-12-21T10:00:00Z").isoformat(),
                         login, u, mid="m1")
              for login, u in (("ivan@mjr.ru", 5), ("stranger@x.ru", 6))]
        with patch.object(yr, "http_get_json",
                          return_value=(200, {"events": ev, "nextPageToken": None})):
            out = yr.audit_fetch(1, "t", "?pageSize=100", target_uids={"5"})
        self.assertEqual(len(out), 1)
        self.assertEqual(yr.norm_uid(out[0]["userUid"]), "5")


class TestInstances(unittest.TestCase):
    """Экземпляры: сортировка событий, копии, статус ящика."""

    def setUp(self):
        self.t0 = iso("2026-12-21T11:59:49Z").isoformat()
        self.t1 = iso("2026-12-21T12:00:00Z").isoformat()
        self.t2 = iso("2026-12-21T12:01:00Z").isoformat()
        self.t3 = iso("2026-12-21T12:02:00Z").isoformat()

    def _ev(self, et, t, mid, folder=None, ftype=None, dest=None):
        return fake_event(et, t, "u@mjr.ru", "5", mid=mid, msgid="A@X",
                          folder=folder, ftype=ftype, dest=dest)

    def test_copy_purge_keeps_original(self):
        # копия (destMid) — отдельный экземпляр; purge копии НЕ удаляет оригинал
        ev = [self._ev("message_receive", self.t0, "M1", ftype="inbox"),
              self._ev("message_copy", self.t1, "M1", dest="M2"),
              self._ev("message_purge", self.t2, "M2")]
        state, inst = yr.box_state(ev, "A@X")
        self.assertEqual(state, "alive")
        self.assertEqual(len(inst), 1)
        self.assertFalse(inst[0]["purged"])
        # полный список экземпляров: оригинал жив, копия удалена окончательно
        full = yr.instances_in_box(ev, "A@X")
        self.assertEqual(len(full), 2)
        by_mid = {x["mid"]: x for x in full}
        self.assertFalse(by_mid["M1"]["purged"])
        self.assertTrue(by_mid["M2"]["purged"])

    def test_all_purged(self):
        ev = [self._ev("message_receive", self.t0, "M1", ftype="inbox"),
              self._ev("message_copy", self.t1, "M1", dest="M2"),
              self._ev("message_purge", self.t2, "M1"),
              self._ev("message_purge", self.t3, "M2")]
        self.assertEqual(yr.box_state(ev, "A@X")[0], "purged")
        full = yr.instances_in_box(ev, "A@X")
        self.assertTrue(all(x["purged"] for x in full))

    def test_move_to_trash(self):
        ev = [self._ev("message_receive", self.t0, "M1", ftype="inbox"),
              self._ev("message_move", self.t1, "M1", ftype="trash")]
        state, inst = yr.box_state(ev, "A@X")
        self.assertEqual(state, "alive")
        self.assertEqual(inst[0]["folder"], "Trash")   # folderType trash -> IMAP-имя

    def test_no_events(self):
        self.assertEqual(yr.box_state([], "A@X")[0], "no_events")

    def test_unrelated_events_ignored(self):
        ev = [self._ev("message_receive", self.t0, "M1", ftype="inbox")]
        self.assertEqual(yr.box_state(ev, "OTHER@X")[0], "no_events")

    def test_events_reverse_order(self):
        # события приходят в обратном хронологическом порядке: purge первым.
        # Сортировка по фактической дате обязательна, иначе «последнее» событие
        # будет receive и экземпляр ошибочно признается живым.
        ev = [self._ev("message_purge", self.t2, "M1"),
              self._ev("message_receive", self.t0, "M1", ftype="inbox")]
        full = yr.instances_in_box(ev, "A@X")
        self.assertEqual(len(full), 1)
        self.assertTrue(full[0]["purged"])
        state, _ = yr.box_state(ev, "A@X")
        self.assertEqual(state, "purged")

    def test_copy_without_own_events_unknown_folder(self):
        # копия без собственных событий: местоположение неопределённо (folder=None)
        ev = [self._ev("message_receive", self.t0, "M1", ftype="inbox"),
              self._ev("message_copy", self.t1, "M1", dest="M2")]
        full = yr.instances_in_box(ev, "A@X")
        by_mid = {x["mid"]: x for x in full}
        self.assertIsNone(by_mid["M2"]["folder"])
        self.assertFalse(by_mid["M2"]["purged"])
        # известная папка копии берётся из destFolderName/destFolderType
        ev2 = [self._ev("message_receive", self.t0, "M1", ftype="inbox"),
               self._ev("message_copy", self.t1, "M1", dest="M3")]
        ev2[1]["destFolderName"] = "Архив"
        by_mid = {x["mid"]: x for x in yr.instances_in_box(ev2, "A@X")}
        self.assertEqual(by_mid["M3"]["folder"], "Архив")

    def test_copy_dest_folder_type(self):
        e = {"eventType": "message_copy", "destFolderType": "trash", "destMid": "M2"}
        self.assertEqual(yr.copy_dest_folder(e), "Trash")   # системная папка -> IMAP-имя
        self.assertIsNone(yr.copy_dest_folder({}))


class TestBoxStatus(unittest.TestCase):
    """Итоговый статус ящика (box_status_from)."""

    def test_all_deleted_only_when_everything_done(self):
        self.assertEqual(yr.box_status_from(["DELETED", "DELETED"]), "DELETED")
        self.assertEqual(yr.box_status_from(["DELETED"]), "DELETED")

    def test_not_deleted_with_pending(self):
        # удалён один экземпляр, другой не удалён -> PARTIAL, а не DELETED
        self.assertEqual(yr.box_status_from(["DELETED", "DECLINED"]), "PARTIAL")
        self.assertEqual(yr.box_status_from(["DELETED", "DELETE_UNKNOWN"]), "PARTIAL")
        self.assertEqual(yr.box_status_from(["DELETED", "DELETE_FAILED"]), "PARTIAL")
        self.assertEqual(yr.box_status_from(["DELETED", "DELETE_MARKED"]), "PARTIAL")

    def test_incomplete_even_after_deletes(self):
        # удалено, но есть непроверенные папки -> SEARCH_INCOMPLETE (не DELETED)
        self.assertEqual(yr.box_status_from(["DELETED"], incomplete=True),
                         "SEARCH_INCOMPLETE")
        self.assertEqual(yr.box_status_from([], incomplete=True), "SEARCH_INCOMPLETE")

    def test_delete_marked(self):
        self.assertEqual(yr.box_status_from(["DELETE_MARKED"]), "DELETE_MARKED")
        self.assertEqual(yr.box_status_from(["FOUND", "DELETE_MARKED"]), "DELETE_MARKED")

    def test_priorities(self):
        self.assertEqual(yr.box_status_from(["DELETE_UNKNOWN"]), "DELETE_UNKNOWN")
        self.assertEqual(yr.box_status_from(["DELETE_FAILED"]), "DELETE_FAILED")
        self.assertEqual(yr.box_status_from(["DECLINED"]), "DECLINED")
        self.assertEqual(yr.box_status_from(["SEARCH_FAILED"]), "SEARCH_FAILED")
        self.assertEqual(yr.box_status_from(["FOUND"]), "FOUND")
        self.assertEqual(yr.box_status_from([]), "FOUND")


class TestSearch(unittest.TestCase):
    """Поиск экземпляров: методы 1-3, честная полнота, SELECT по контракту imaplib."""

    MSG = "12345@mail.ru"
    SINCE = "21-Dec-2026"
    BEFORE = "22-Dec-2026"
    HDR_OK = (b"Message-ID: <12345@mail.ru>\r\nSubject: Test\r\n"
              b"From: Sender <s@x.com>\r\n\r\n")
    HDR_OTHER = (b"Message-ID: <other@x.ru>\r\nSubject: Test\r\n"
                 b"From: Sender <s@x.com>\r\n\r\n")

    def test_select_real_contract(self):
        # SELECT -> ('OK', [b'35']): EXISTS в результате select; UIDVALIDITY —
        # через response('UIDVALIDITY'); отсутствие UIDVALIDITY -> uv=None
        conn = FakeConn(sel_seq(exists=b"35", uv=b"555"))
        cand, err, uv, ex = yr.select_folder(conn, "INBOX", readonly=True)
        self.assertEqual(cand, "INBOX")
        self.assertEqual(err, "")
        self.assertEqual(uv, 555)
        self.assertEqual(ex, 35)
        self.assertEqual(conn.selects, [("INBOX", True)])
        conn2 = FakeConn(sel_ok_no_uv())
        cand, err, uv, ex = yr.select_folder(conn2, "INBOX", readonly=True)
        self.assertIsNone(uv)
        self.assertEqual(cand, "INBOX")
        conn3 = FakeConn([("select", None, imaplib.IMAP4.error("bad folder"))])
        cand, err, uv, ex = yr.select_folder(conn3, "Нет", readonly=True)
        self.assertIsNone(cand)
        self.assertTrue(err)

    def test_select_closing_removed(self):
        # в select_folder не должно быть conn.close() (это разрушает EXAMINE-папку)
        src = open(yr.__file__, encoding="utf-8").read()
        self.assertNotIn(".close()", src)

    def test_method1_no_fallback_to_method2(self):
        # метод 1 нашёл точный Message-ID -> метод 2 не запускается
        seq = sel_seq()
        seq.append(("uid:SEARCH:CHARSET", None, search_ok(b"10 11")))
        meta10 = (b"* 1 FETCH (UID 10 FLAGS () INTERNALDATE "
                  b'"21-Dec-2026 14:59:49 +0300" '
                  b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {%d}\r\n"
                  % len(self.HDR_OK))
        meta11 = (b"* 2 FETCH (UID 11 FLAGS () INTERNALDATE "
                  b'"21-Dec-2026 14:59:49 +0300" '
                  b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {%d}\r\n"
                  % len(self.HDR_OTHER))
        seq.append(("uid:FETCH:10,11|", None,
                    ("OK", [(meta10, self.HDR_OK), (meta11, self.HDR_OTHER)])))
        conn = FakeConn(seq)
        box = {}
        hits, verified, method, err = yr.search_folder_instances(
            conn, box, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertTrue(verified)
        self.assertEqual(method, "SUBJECT")
        self.assertEqual([h[0] for h in hits], [b"10"])
        # контекст ящика обновлён после SELECT
        self.assertEqual(box["folder"], "INBOX")
        self.assertEqual(box["uidvalidity"], 555)
        self.assertEqual(box["readonly"], True)
        self.assertEqual(len(conn.calls), 4)   # select, response, SEARCH, FETCH
        self.assertNotIn("close", [c[0] for c in conn.calls])

    def test_subject_other_then_date_finds(self):
        # поиск по теме вернул кандидатов без точного совпадения Message-ID:
        # ОБЯЗАТЕЛЬНЫЙ переход к поиску по дате
        seq = sel_seq()
        seq.append(("uid:SEARCH:CHARSET", None, search_ok(b"10")))
        meta10 = (b"* 1 FETCH (UID 10 FLAGS () INTERNALDATE "
                  b"\"21-Dec-2026 14:59:49 +0300\" "
                  b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {23}\r\nMessage-ID: <other@x.ru>\r\n\r\n")
        seq.append(("uid:FETCH:10|", None, fetch_data(meta10, self.HDR_OTHER)))
        seq.append(("uid:SEARCH:None", None, search_ok(b"11")))
        meta11 = (b"* 1 FETCH (UID 11 FLAGS () INTERNALDATE "
                  b"\"21-Dec-2026 14:59:49 +0300\" "
                  b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {19}\r\nMessage-ID: <12345@mail.ru>\r\n\r\n")
        seq.append(("uid:FETCH:11|", None, fetch_data(meta11, self.HDR_OK)))
        conn = FakeConn(seq)
        hits, verified, method, err = yr.search_folder_instances(
            conn, {}, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertTrue(verified)
        self.assertEqual(method, "DATE")
        self.assertEqual([h[0] for h in hits], [b"11"])

    def test_method2_empty_verified_notfound(self):
        seq = sel_seq()
        seq.append(("uid:SEARCH:None", None, search_ok(b"")))
        conn = FakeConn(seq)
        hits, verified, method, err = yr.search_folder_instances(
            conn, {}, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertTrue(verified)
        self.assertEqual(hits, [])
        self.assertEqual(err, "")

    def test_subject_candidates_conflict_with_empty_date(self):
        # противоречие результатов SEARCH (тема нашла кандидатов, дата — пусто)
        # недоверяемо: идём к резервному скану, а не возвращаем verified
        seq = sel_seq(exists=b"1")
        seq.append(("uid:SEARCH:CHARSET", None, search_ok(b"10")))
        meta10 = (b"* 1 FETCH (UID 10 FLAGS () INTERNALDATE "
                  b"\"21-Dec-2026 14:59:49 +0300\" "
                  b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {23}\r\nMessage-ID: <other@x.ru>\r\n\r\n")
        seq.append(("uid:FETCH:10|", None, fetch_data(meta10, self.HDR_OTHER)))
        seq.append(("uid:SEARCH:None", None, search_ok(b"")))
        seq.append(("fetch:1:1:", None,
                    fetch_data(OTHER_META, self.HDR_OTHER)))
        conn = FakeConn(seq)
        hits, verified, method, err = yr.search_folder_instances(
            conn, {}, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        # полный скан (1 письмо) честно подтверждает отсутствие: verified
        self.assertTrue(verified)
        self.assertEqual(method, "SCAN")
        self.assertEqual(hits, [])

    def test_fetch_bytes_and_tuple_responses(self):
        # FETCH возвращает смесь bytes и tuple, а также литералы {N}\r\n в meta
        seq = sel_seq()
        seq.append(("uid:SEARCH:CHARSET", None, search_ok(b"10")))
        meta = (b"* 1 FETCH (UID 10 FLAGS () INTERNALDATE "
                b'"21-Dec-2026 14:59:49 +0300" '
                b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {%d}\r\n"
                % len(self.HDR_OK))
        seq.append(("uid:FETCH:10|", None,
                    ("OK", [(meta, self.HDR_OK), b"* 99 EXPUNGE"])))   # мусорный untagged в данных FETCH
        conn = FakeConn(seq)
        hits, verified, method, err = yr.search_folder_instances(
            conn, {}, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertTrue(verified)
        self.assertEqual([h[0] for h in hits], [b"10"])

    def test_fetch_batch_error_partial(self):
        # ошибка в середине FETCH-партии: сначала успешные кандидаты, потом сбой;
        # ответ неполный -> не verified, переход к методу 2
        seq = sel_seq()
        seq.append(("uid:SEARCH:CHARSET", None, search_ok(b"10,11")))
        meta10 = (b"* 1 FETCH (UID 10 FLAGS () INTERNALDATE "
                  b"\"21-Dec-2026 14:59:49 +0300\" "
                  b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {23}\r\nMessage-ID: <other@x.ru>\r\n\r\n")
        seq.append(("uid:FETCH:10,11|", None, fetch_data(meta10, self.HDR_OTHER)))
        conn = FakeConn(seq)
        hits, verified, method, err = yr.search_folder_instances(
            conn, {}, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertFalse(verified)
        self.assertEqual(method, "SCAN")

    def test_fallback_scan_finds(self):
        # резервный FETCH-скан находит нужный Message-ID без SEARCH
        seq = [("fetch:1:1:", None,
                fetch_data(MIDONLY_META, self.HDR_OK))]
        conn = FakeConn(seq)
        hits, done, scanned = yr.fallback_scan(conn, 1, self.MSG, self.SINCE,
                                               self.BEFORE)
        self.assertEqual([h[0] for h in hits], [b"10"])
        self.assertTrue(done)
        self.assertEqual(scanned, 1)

    def test_fallback_scan_two_days(self):
        # диапазон из двух дней (соседний день письма) полностью проверяется;
        # письма другого дня пропускаются по Message-ID, попадания — по обоим дням
        m22 = (b"* 1 FETCH (UID 19 INTERNALDATE "
               b"\"22-Dec-2026 10:00:00 +0300\" "
               b"BODY[HEADER.FIELDS (MESSAGE-ID)] {19}\r\n")
        m21 = (b"* 1 FETCH (UID 21 INTERNALDATE "
               b'"21-Dec-2026 10:00:00 +0300" '
               b"BODY[HEADER.FIELDS (MESSAGE-ID)] {19}\r\n")
        items = [(OTHER_META, self.HDR_OTHER),
                 (m22, self.HDR_OK),
                 (m21, self.HDR_OTHER)]
        seq = [("fetch:1:3:", None, ("OK", items))]
        conn = FakeConn(seq)
        hits, done, scanned = yr.fallback_scan(conn, 3, self.MSG, self.SINCE,
                                               "23-Dec-2026")
        self.assertEqual([h[0] for h in hits], [b"19"])   # экземпляр во второй день
        self.assertTrue(done)
        self.assertEqual(scanned, 3)

    def test_fallback_scan_limit_with_hit(self):
        # найден один экземпляр, но достигнут лимит: не объявлять скан завершённым
        items = []
        for uid in range(6, 11):
            meta = (b"* 1 FETCH (UID %d INTERNALDATE "
                    b"\"21-Dec-2026 14:59:49 +0300\" " % uid +
                    b"BODY[HEADER.FIELDS (MESSAGE-ID)] {18}\r\nMessage-ID: <5@mail.ru>\r\n\r\n")
            if uid == 10:
                meta = (b"* 1 FETCH (UID 10 INTERNALDATE "
                        b"\"21-Dec-2026 14:59:49 +0300\" "
                        b"BODY[HEADER.FIELDS (MESSAGE-ID)] {19}\r\nMessage-ID: <12345@mail.ru>\r\n\r\n")
            items.append((meta, b"Message-ID: <5@mail.ru>\r\n\r\n"
                          if uid != 10 else b"Message-ID: <12345@mail.ru>\r\n\r\n"))
        seq = [("fetch:1:10:", None, ("OK", items))]
        conn = FakeConn(seq)
        with patch.object(yr, "SCAN_MAX", 3):
            hits, done, scanned = yr.fallback_scan(conn, 10, self.MSG,
                                                   self.SINCE, self.BEFORE)
        self.assertEqual(len(hits), 1)   # экземпляр найден...
        self.assertFalse(done)           # ...но охват неполный
        self.assertGreaterEqual(scanned, 3)

    def test_fallback_scan_concurrent_expunge_dedup(self):
        # конкурентные удаления смещают seq: дубли UID в партиях дедупятся,
        # а не считаются повторными попаданиями
        meta = (b"* 1 FETCH (UID 10 INTERNALDATE "
                b"\"21-Dec-2026 14:59:49 +0300\" "
                b"BODY[HEADER.FIELDS (MESSAGE-ID)] {19}\r\nMessage-ID: <12345@mail.ru>\r\n\r\n")
        item = (meta, self.HDR_OK)
        seq = [("fetch:501:1000:", None, ("OK", [item, item])),
               ("fetch:1:500:", None, ("OK", [item, item]))]
        conn = FakeConn(seq)
        hits, done, scanned = yr.fallback_scan(conn, 1000, self.MSG, self.SINCE,
                                               self.BEFORE)
        self.assertEqual(len(hits), 1)   # один и тот же UID не считается дважды
        self.assertTrue(done)
        self.assertEqual(scanned, 1)

    def test_same_uid_two_folders_different_messages(self):
        # одно и то же число UID в разных папках — это разные письма:
        # контекст папки (box) обновляется после каждого SELECT
        seq1 = sel_seq() + [
            ("uid:SEARCH:CHARSET", None, search_ok(b"10")),
            ("uid:FETCH:10|", None, fetch_data(MIDONLY_META, self.HDR_OK)),
        ]
        seq2 = sel_seq(exists=b"1") + [
            ("uid:SEARCH:CHARSET", None, search_ok(b"10")),
            ("uid:FETCH:10|", None, fetch_data(OTHER_META, self.HDR_OTHER)),
            ("uid:SEARCH:None", None, search_ok(b"")),
            ("fetch:1:1:", None, fetch_data(OTHER_META, self.HDR_OTHER)),
        ]
        conn1, conn2 = FakeConn(seq1), FakeConn(seq2)
        box = {}
        h1, v1, _m, _e = yr.search_folder_instances(
            conn1, box, "INBOX", self.MSG, self.SINCE, self.BEFORE, "Test")
        h2, v2, _m, _e = yr.search_folder_instances(
            conn2, box, "Trash", self.MSG, self.SINCE, self.BEFORE, "Test")
        self.assertTrue(v1 and v2)
        self.assertEqual([h[0] for h in h1], [b"10"])   # в INBOX это нужное письмо
        self.assertEqual(h2, [])                        # в Trash тот же UID — другое письмо
        self.assertEqual(box["folder"], "Trash")       # контекст — последняя открытая папка
        # перед удалением delete_instance открывает папку экземпляра, а не последнюю найденную
        conn3 = FakeConn(sel_seq() + [
            ("uid:FETCH:10|(UID)", None, ("OK", [b""])),
            ("uid:FETCH:10|", None, fetch_data(MIDONLY_META, self.HDR_OK)),
            ("uid:STORE:", None, ("OK", [b""])),
            ("uid:EXPUNGE:", None, ("OK", [b""])),
        ])
        box3 = {"conn": conn3, "folder": "Trash", "uidvalidity": 555}
        st, reason = yr.delete_instance(
            box3, "INBOX", b"10",
            {"msgid": self.MSG, "sender_email": "s@x.com", "subject": "Test"},
            want_uv=555)
        self.assertEqual(st, "DELETED")
        self.assertEqual(conn3.selects[-1], ("INBOX", False))


class TestDelete(unittest.TestCase):
    """Удаление: контекст папки, UIDVALIDITY, точная сверка, dry-run."""

    MSG = "12345@mail.ru"
    HDR_OK = (b"Message-ID: <12345@mail.ru>\r\nSubject: Test\r\n"
              b"From: Sender <s@x.com>\r\n\r\n")
    CARD = {"msgid": "12345@mail.ru", "sender_email": "s@x.com", "subject": "Test"}
    HDR_META = (b"* 1 FETCH (UID 10 FLAGS () INTERNALDATE "
                b"\"21-Dec-2026 14:59:49 +0300\" "
                b"BODY[HEADER.FIELDS (MESSAGE-ID SUBJECT FROM DATE)] {61}\r\n")

    def _conn(self, extra=()):
        return FakeConn(list(sel_seq()) + [
            ("uid:FETCH:10|", None, fetch_data(self.HDR_META, self.HDR_OK)),
            ("uid:FETCH:10|(UID)", None, ("OK", [b""])),
            ("uid:STORE:", None, ("OK", [b""])),
            ("uid:EXPUNGE:", None, ("OK", [b""])),
        ] + list(extra))

    def _box(self, conn, dry_run=False):
        return {"conn": conn, "email": "u@x", "folder": "INBOX",
                "uidvalidity": 555, "readonly": True, "dry_run": dry_run}

    def test_dry_run_no_state_changing_calls(self):
        # --dry-run: SELECT разрешён (readonly), STORE/EXPUNGE/CLOSE — нет;
        # dry-run имеет приоритет над --yes
        conn = FakeConn(sel_seq())
        box = self._box(conn, dry_run=True)
        st, reason = yr.delete_instance(box, "INBOX", b"10", dict(self.CARD, idate=None))
        self.assertEqual(st, "DRY_RUN")
        self.assertEqual(conn.selects, [("INBOX", False)])   # EXAMINE-режим по умолчанию? нет: delete пишет — но до dry-run мы выходим
        actions = [c[0].split(":")[0] for c in conn.calls]
        for forbidden in ("store", "expunge", "close"):
            self.assertNotIn(forbidden, actions)

    def test_no_uidplus_refused(self):
        conn = FakeConn(sel_seq(), capabilities=(b"IMAP4REV1",))
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("UIDPLUS", reason)

    def test_missing_uidvalidity_forbidden(self):
        # UIDVALIDITY недоступен -> удаление ЗАПРЕЩЕНО
        conn = FakeConn(sel_ok_no_uv())
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("UIDVALIDITY", reason)
        actions = [c[0] for c in conn.calls]
        self.assertNotIn("store", actions)

    def test_uidvalidity_changed_retry(self):
        # UIDVALIDITY изменился с момента поиска (want_uv) -> повторный поиск
        conn = FakeConn([("select", None, ("OK", [b"35"])),
                         ("response:UIDVALIDITY", None, ("UIDVALIDITY", [b"999"]))])
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD),
                                        want_uv=555)
        self.assertEqual(st, "RETRY_SEARCH")

    def test_message_id_mismatch(self):
        hdr = b"Message-ID: <wrong@x.ru>\r\nSubject: Test\r\nFrom: Sender <s@x.com>\r\n\r\n"
        conn = FakeConn(sel_seq() + [
            ("uid:FETCH:10|", None, fetch_data(self.HDR_META, hdr)),
        ])
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("ЗАПРЕЩЕНО", reason)

    def test_sender_exact_match(self):
        # отправитель сравнивается как точный разобранный адрес (parseaddr):
        # подстрока адреса не должна считаться совпадением
        hdr = (b"Message-ID: <12345@mail.ru>\r\nSubject: Test\r\n"
               b"From: Sneaky <s@x.com.evil>\r\n\r\n")
        conn = FakeConn(sel_seq() + [
            ("uid:FETCH:10|", None, fetch_data(self.HDR_META, hdr)),
        ])
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("отправитель", reason)

    def test_expunge_network_error_unknown(self):
        conn = FakeConn(sel_seq() + [
            ("uid:FETCH:10|", None, fetch_data(self.HDR_META, self.HDR_OK)),
            ("uid:STORE:", None, ("OK", [b""])),
            ("uid:EXPUNGE:", None, ("OK", [b""])),
            ("uid:FETCH:10|(UID)", None, ("OK", [b"*"]),),
        ])
        # последний FETCH вернул один элемент -> письмо ещё в папке
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("всё ещё в папке", reason)

    def test_ok_path(self):
        conn = self._conn()
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETED")
        verbs = [c[0].split(":")[1] for c in conn.calls if c[0].startswith("uid:")]
        self.assertIn("STORE", verbs)
        self.assertIn("EXPUNGE", verbs)

    def test_delete_from_trash(self):
        # удаление открывает папку Trash (контекст переключается)
        conn = self._conn()
        st, _r = yr.delete_instance(self._box(conn), "Trash", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETED")
        self.assertEqual(conn.selects[-1], ("Trash", False))
        self.assertEqual(conn.selects[0], ("Trash", False))

    def test_delete_marked(self):
        # STORE выполнен, UID EXPUNGE отклонён: DELETE_MARKED (не DELETE_FAILED)
        conn = FakeConn(sel_seq() + [
            ("uid:FETCH:10|", None, fetch_data(self.HDR_META, self.HDR_OK)),
            ("uid:STORE:", None, ("OK", [b""])),
            ("uid:EXPUNGE:", None, ("NO", [b"OVERQUOTA"])),
        ])
        st, reason = yr.delete_instance(self._box(conn), "INBOX", b"10", dict(self.CARD))
        self.assertEqual(st, "DELETE_MARKED")
        verbs = [c[0].split(":")[1] for c in conn.calls if c[0].startswith("uid:")]
        # повторный STORE/EXPUNGE вслепую не выполняется: EXPUNGE один раз
        self.assertEqual(verbs.count("EXPUNGE"), 1)


# ---------------------------------------------------------------- main()
def call_main(argv, dir_page, audit_pages, imap_connect=None, creds=True,
              env_extra=None):
    """Сквозной вызов main() с подменой сети и IMAP.
    dir_page: (status, json) — ответ Directory;
    audit_pages: (page_send, page_recv, page_stage4) — ответы аудита по типам.
    env_extra — дополнение к .env (например Y360_RECALL_SKIP_EMAILS).
    Возвращает (rc, box_stats последнего show_summary)."""
    import urllib.parse as up

    def fake_http(url, token):
        path = up.urlparse(url).path
        q = up.urlparse(url).query
        if "directory" in path:
            return dir_page
        if "includeUids=" in q:
            return (200, {"events": audit_pages[2], "nextPageToken": None})
        if "types=mailbox_send&" in q:
            return (200, {"events": audit_pages[0], "nextPageToken": None})
        # types=message_receive: и якорь (этап 2), и приёмы (этап 3) — данные одни
        return (200, {"events": audit_pages[1], "nextPageToken": None})

    captured = {}

    def fake_summary(box_stats, *a, **kw):
        captured.clear()
        captured.update(box_stats)

    env = {"Y360_AUDIT_TOKEN": "t", "Y360_ORG": "1"}
    if creds:
        env["YANDEX_SERVICE_APP_ID"] = "appid"
        env["YANDEX_SERVICE_APP_SECRET"] = "appsecret"
    if env_extra:
        env.update(env_extra)
    patchers = [patch.object(yr, "load_env", return_value=env),
                patch.object(sys, "argv", argv),
                patch.object(yr, "http_get_json", side_effect=fake_http),
                patch.object(yr, "service_token", return_value="tok"),
                patch.object(yr, "imap_connect", side_effect=imap_connect),
                patch.object(yr, "show_summary", side_effect=fake_summary),
                patch.object(yr.time, "sleep", return_value=None)]
    for p in patchers:
        p.start()
    try:
        rc = yr.main()
    finally:
        for p in patchers:
            p.stop()
    return rc, captured


def arg_list(from_addr="ext@out.ru", subject="test", extra=()):
    # --yes во всех автотестах: интерактивный ввод не моделируем
    return ["y360_recall.py", "--start", "2026-12-21 14:58", "--end", "2026-12-21 15:00",
            "--from", from_addr, "--subject", subject, "--yes"] + list(extra)


ANCHOR = {"eventType": "message_receive",
          "date": "2026-12-21T11:59:50Z",
          "userLogin": "u888@example.com", "userUid": "888",
          "msgId": "<A@X>", "mid": "M1",
          "from": "Test <ext@out.ru>", "subject": "test", "uniqId": "a1"}


class TestMain(unittest.TestCase):
    """Сквозные тесты main(): нормализация UID, dry-run, изоляция ошибок, SKIP."""

    def test_external_sender_uid_string(self):
        # P0-баг v2.4: внешний отправитель, аудит userUid="888" (string),
        # каталог id=888 (int) — v2.4 возвращала 0 получателей
        dir_page = (200, {"items": [{"id": 888, "email": "u888@example.com"}],
                          "total": 1})
        audit_pages = ([], [ANCHOR], [ANCHOR])
        rc, stats = call_main(arg_list(), dir_page, audit_pages, creds=False)
        self.assertEqual(rc, 0)
        # получатель найден (не «Получателей письма в аудите не найдено»)
        self.assertEqual(stats, {"u888@example.com": "SEARCH_FAILED"})

    def test_skip_alias_by_uid(self):
        # исключённый ящик получил письмо на алиас: SKIP по uid не даёт обработать
        dir_page = (200, {"items": [{"id": 77, "email": "main@example.com",
                                     "aliases": ["alias@example.com"]}],
                          "total": 1})
        ev = dict(ANCHOR, userUid="77", userLogin="alias@example.com")
        audit_pages = ([], [ev], [ev])
        rc, stats = call_main(arg_list(), dir_page, audit_pages, creds=False,
                              env_extra={yr.ENV_SKIP: "main@example.com"})
        self.assertEqual(rc, 0)
        # SKIP срабатывает на этапе приёмов: до show_summary дело не доходит
        self.assertEqual(stats, {})

    def test_dry_run_no_destructive_calls(self):
        # --dry-run (и с --yes): STORE/EXPUNGE/CLOSE не вызываются вообще
        # якорный Message-ID из аудита — как в ящике, иначе честная сверка пропустит письмо
        HDR_A = b"Message-ID: <A@X>\r\nSubject: Test\r\n\r\n"
        dir_page = (200, {"items": [{"id": 42, "email": "user42@example.com"}],
                          "total": 1})
        ev = dict(ANCHOR, userUid="42", userLogin="user42@example.com")
        audit_pages = ([], [ev], [ev])
        conn = FakeConn([
            ("list", None, ("OK", [b'INBOX\r\n'])),
            ("select", None, ("OK", [b"35"])),
            ("response:UIDVALIDITY", None, ("UIDVALIDITY", [b"555"])),
            ("uid:SEARCH:CHARSET", None, search_ok(b"10")),
            ("uid:FETCH:10|", None, fetch_data(HDR_META, HDR_A)),
            # повторное открытие папки экземпляра перед полным FETCH (v2.4.1)
            ("select", None, ("OK", [b"35"])),
            ("response:UIDVALIDITY", None, ("UIDVALIDITY", [b"555"])),
            ("uid:FETCH:10|", None, fetch_data(HDR_META, HDR_A)),
        ])
        rc, stats = call_main(arg_list(extra=["--yes", "--dry-run"]),
                              dir_page, audit_pages, imap_connect=lambda *a: conn)
        self.assertEqual(rc, 0)
        self.assertEqual(stats, {"user42@example.com": "FOUND"})
        actions = [c[0].split(":")[0] for c in conn.calls]
        for forbidden in ("store", "expunge", "close"):
            self.assertNotIn(forbidden, actions)

    def test_error_isolation(self):
        # сбой входа в первый ящик не блокирует второй
        dir_page = (200, {"items": [
            {"id": 1, "email": "b1@example.com"},
            {"id": 2, "email": "b2@example.com"}], "total": 2})
        ev1 = dict(ANCHOR, userUid="1", userLogin="b1@example.com")
        ev2 = dict(ANCHOR, userUid="2", userLogin="b2@example.com",
                   date="2026-12-21T11:59:55Z", uniqId="a2", mid="M2")
        audit_pages = ([], [ev1, ev2], [ev1, ev2])
        conn2 = FakeConn([
            ("list", None, ("OK", [b'INBOX\r\n'])),
            ("select", None, ("OK", [b"35"])),
            ("response:UIDVALIDITY", None, ("UIDVALIDITY", [b"555"])),
            ("uid:SEARCH:CHARSET", None, search_ok(b"")),
            ("uid:SEARCH:None", None, search_ok(b"")),
        ])

        def connect(user, tok):
            if user.startswith("b1"):
                raise ConnectionError("session refused")
            return conn2

        rc, stats = call_main(arg_list(), dir_page, audit_pages,
                              imap_connect=connect)
        self.assertEqual(rc, 0)
        self.assertEqual(stats, {"b1@example.com": "SEARCH_FAILED",
                                 "b2@example.com": "NOT_FOUND"})


if __name__ == "__main__":
    unittest.main(verbosity=2)
