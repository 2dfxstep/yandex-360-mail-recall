# -*- coding: utf-8 -*-
"""Mock-тесты y360_recall.py v2.5 — 22 сценария ТЗ.

ВАЖНО: успешное прохождение mock-тестов НЕ доказывает работоспособность на
реальном сервере Яндекса (форматы ответов, задержки аудита, реальное поведение
SEARCH проверяются только живой диагностикой testimap.py и --probe-filters).
"""
import email
import imaplib
import io
import json
import re
import time
import unittest
import urllib.error
from datetime import datetime, timedelta, timezone
from unittest import mock

import y360_recall as Y

MSK = Y.MSK
MSGID = "inc-1234@example.net"
ORG = "12345678"
TOK = "audit-token"
ENV = {"YANDEX_SERVICE_APP_ID": "app", "YANDEX_SERVICE_APP_SECRET": "sec"}
Y.API_MIN_INTERVAL = 0.0          # тесты не ждут межзапросной паузы
Y.API_CALLS[0] = 0


class L:
    """Письмо в fake-ящике."""

    def __init__(self, uid, msgid=MSGID, subject="Тестовое письмо",
                 frm="spam@example.com", idate="01-Dec-2026 12:30:00 +0300",
                 flags=r"\Seen", date_hdr="Tue, 01 Dec 2026 12:00:00 +0300"):
        self.uid, self.msgid, self.subject = uid, msgid, subject
        self.frm, self.idate, self.flags = frm, idate, flags
        self.date_hdr = date_hdr


class FakeIMAP:
    """Минимальный mock imaplib-соединения: папки -> {uid: L}."""

    def __init__(self, folders, uv=1712345678, caps=("UIDPLUS", "IMAP4REV1"),
                 uv_given=True, reselect_uv=None, noselect=(),
                 uid_after_header=False, fetch_fail=0, errors=()):
        self.folders = dict(folders)
        self.capabilities = list(caps)
        self.uv, self.uv_given, self.reselect_uv = uv, uv_given, reselect_uv
        self.noselect, self.uid_after_header, self.fetch_fail = noselect, uid_after_header, fetch_fail
        self.errors = dict(errors)
        self.selected, self.literal = None, None
        self.expunged, self.stored, self.reselects = [], [], 0

    # ---------------------------------------------------------- служебное
    def _resolve(self, name):
        n = name[1:-1] if (name.startswith('"') and name.endswith('"') and len(name) > 2) else name
        if n in self.folders:
            return n
        for k in self.folders:
            if k == Y.decode_mod_utf7(n):
                return k
        return None

    def _hdr(self, l):
        return ("Message-ID: %s\r\nFrom: %s\r\nSubject: %s\r\nDate: %s\r\n\r\n"
                % (l.msgid, l.frm, l.subject, l.date_hdr)).encode()

    def _range_uids(self, keys, by_seq=False):
        box = self.folders[self.selected]
        if by_seq:
            m = re.match(r"(\d+):(\d+)$", keys)
            uids = sorted(box, key=int)
            if m:
                lo, hi = int(m.group(1)), int(m.group(2))
                seq = uids[max(0, lo - 1):hi]
            else:
                seq = [uids[int(keys) - 1]] if 0 < int(keys) <= len(uids) else []
            return [box[u] for u in seq]
        return [box[u] for u in keys.split(",") if u in box]

    # ------------------------------------------------------------- интерфейс
    def select(self, folder, readonly=False):
        if "SELECT" in self.errors:
            raise self.errors["SELECT"]
        real = self._resolve(folder)
        if real is None:
            raise imaplib.IMAP4.error("NO no such mailbox")
        self.selected = real
        if self.reselect_uv is not None:
            self.uv, self.reselect_uv = self.reselect_uv, None
        return ("OK", [b"%d" % len(self.folders[real])])

    def response(self, name):
        if name == "UIDVALIDITY" and self.selected and self.uv_given:
            return ("OK", [b"%d" % self.uv])
        return ("OK", [None])

    def list(self):
        if "LIST" in self.errors:
            raise self.errors["LIST"]
        out = []
        for k in self.folders:
            attr = (r"(\Noselect \HasNoChildren)" if k in self.noselect
                    else r"(\HasNoChildren)")
            out.append((r'%s "/" "%s"' % (attr, k)).encode())
        return ("OK", out)

    def _search(self, args):
        text = " ".join((a.decode() if isinstance(a, bytes) else str(a))
                        for a in args if a is not None)
        since = re.search(r"SINCE (\d{1,2}-\w{3}-\d{4})", text)
        before = re.search(r"BEFORE (\d{1,2}-\w{3}-\d{4})", text)
        on = re.search(r"ON (\d{1,2}-\w{3}-\d{4})", text)
        days = [on.group(1)] if on else Y.day_span(since.group(1) if since else None,
                          before.group(1) if before else None)
        lit = self.literal
        out = []
        for uid, l in sorted(self.folders[self.selected].items(), key=lambda kv: int(kv[0])):
            idt = Y.parse_internaldate(l.idate)
            if idt is None or Y.idate_msk_day(idt) not in days:
                continue
            if lit is not None:
                if lit.decode("utf-8", "replace").lower() not in l.subject.lower():
                    continue
            out.append(uid)
        return out

    def uid(self, cmd, *args):
        if cmd == "SEARCH":
            if "SEARCH" in self.errors:
                raise self.errors["SEARCH"]
            if self.selected is None:
                raise imaplib.IMAP4.error("BAD no folder selected")
            uids = self._search(args)
            return ("OK", [b" ".join(u.encode() for u in uids)])
        if cmd == "FETCH":
            if "FETCH" in self.errors:
                raise self.errors["FETCH"]
            if not self.folders.get(self.selected):
                return ("OK", [None])
            if self.fetch_fail > 0:
                self.fetch_fail -= 1
                return ("OK", [])
            out = []
            for l in self._range_uids(args[0].decode() if isinstance(args[0], bytes) else args[0]):
                hdr = self._hdr(l)
                if self.uid_after_header:
                    meta = ('1 (BODY[HEADER.FIELDS (MESSAGE-ID FROM SUBJECT DATE)] {%d}' % len(hdr))
                    out.append((meta.encode(), hdr))
                    out.append((' UID %s FLAGS (%s) INTERNALDATE "%s")' % (l.uid, l.flags, l.idate)).encode())
                    continue
                else:
                    meta = ('UID %s FLAGS (%s) INTERNALDATE "%s" '
                            'BODY[HEADER.FIELDS (MESSAGE-ID FROM SUBJECT DATE)] {%d}'
                            % (l.uid, l.flags, l.idate, len(hdr)))
                out.append((meta.encode(), hdr))
            return ("OK", out or [None])
        if cmd == "STORE":
            self.stored.append((self.selected, args[0]))
            return ("OK", [None])
        if cmd == "EXPUNGE":
            u = args[0].decode() if isinstance(args[0], bytes) else str(args[0])
            self.expunged.append((self.selected, u))
            self.folders[self.selected].pop(u, None)
            return ("OK", [b"%s" % u.encode()])
        raise imaplib.IMAP4.error("BAD unexpected: %s" % cmd)

    def fetch(self, rng, spec):
        """Для fallback-скана (без UID FETCH): seq -> письма."""
        if "FETCH" in self.errors:
            raise self.errors["FETCH"]
        out = []
        for l in self._range_uids(rng, by_seq=True):
            hdr = self._hdr(l)
            meta = ('UID %s FLAGS (%s) INTERNALDATE "%s" BODY[HEADER.FIELDS (MESSAGE-ID FROM SUBJECT DATE)] {%d}'
                    % (l.uid, l.flags, l.idate, len(hdr)))
            out.append((meta.encode(), hdr))
        return ("OK", out)

    def logout(self):
        return ("BYE", [b""])


def mkrec(email_addr, uid, instances=None, folder="inbox", **kw):
    r = {"email": email_addr, "uid": uid, "external": False, "skip": False,
         "recv_iso": "2026-12-01T09:30:00Z", "mid0": "M1",
         "folder": folder, "folder_guess": False, "instances": instances or [],
         "hits": [], "checked": set(), "incomplete": set(), "imap_err": None,
         "result": None, "folders": [], "audit_note": "", "seen_mids": set()}
    r.update(kw)
    return r


def instance(mid="M1", folder="INBOX", purged=False):
    return {"mid": mid, "purged": purged, "folder": folder, "last": ("", "")}


def patch_connect(fake):
    return mock.patch.object(Y, "connect_box", return_value={"conn": fake, "token": "T",
                                                             "user": "u@example.com", "env": ENV})


# ---------------------------------------------------------------- каталог
USERS = [{"id": "1001", "email": "a@example.com", "aliases": ["a1@example.com", "A2@example.com"]},
         {"id": "1002", "email": "b@example.com"},
         {"id": "1003", "email": "c@example.com"},
         {"id": "2000", "email": "sender@example.com"}]

LOGIN_BY_UID = {u["id"]: u["email"] for u in USERS}


class TestCatalog(unittest.TestCase):
    def _serve(self, user_list):
        def fake(url, token, **kw):
            if "directory/v1" in url:
                return 200, {"users": user_list}
            if "directory" in url:
                return 200, {"items": user_list, "total": len(user_list)}
            return 200, {}
        return fake

    def test_new_api_with_aliases(self):
        with mock.patch.object(Y, "http_get_json", self._serve(USERS)):
            dmap, dcanon = Y.directory_map(ORG, TOK)
        self.assertEqual(dmap["a@example.com"], "1001")
        self.assertEqual(dmap["a1@example.com"], "1001")
        self.assertEqual(dmap["a2@example.com"], "1001")
        self.assertEqual(dcanon["1001"], "a@example.com")

    def test_old_api_fallback(self):
        def fake(url, token, **kw):
            if "directory/v1" in url:
                return 200, {"users": USERS}
            return 599, {}
        with mock.patch.object(Y, "http_get_json", fake):
            dmap, dcanon = Y.directory_map(ORG, TOK)
        self.assertEqual(dmap["c@example.com"], "1003")


# ------------------------------------------------------------ norm_uid (сц.22)
class TestNormUid(unittest.TestCase):
    def test_int_str_leading_zero_same_uid(self):
        self.assertEqual(Y.norm_uid(1001), "1001")
        self.assertEqual(Y.norm_uid("1001"), "1001")
        self.assertEqual(Y.norm_uid("01001"), "1001")
        self.assertEqual(Y.norm_uid(1001), Y.norm_uid("01001"))
        self.assertEqual(Y.norm_uid("66015745741163000001"), "66015745741163000001")
        self.assertIsNone(Y.norm_uid("abc"))
        self.assertIsNone(Y.norm_uid(None))

    def test_events_mixed_uid_types_collected(self):
        """Сц.22: userUid приходит int и str с нулём — события группируются."""
        events = [
            {"eventType": "message_receive", "userUid": 1001, "mid": "M1", "date": "2026-12-01T09:30:00Z"},
            {"eventType": "message_receive", "userUid": "01001", "mid": "M1", "date": "2026-12-01T09:31:00Z"},
        ]
        for e in events:
            e["msgId"] = MSGID
        self.assertEqual(len(Y.instances_in_box(events, MSGID)), 1)


# ---------------------------------------------------------- audit_query (сц.20)
class TestAuditQuery(unittest.TestCase):
    def _ok(self, events, npages=1):
        def fake(url, token, **kw):
            self.calls.append(url)
            return 200, {"events": events, **({"nextPageToken": "p2"} if npages > 1 else {})}
        return fake

    def setUp(self):
        self.calls = []

    def test_pagination_and_client_filter(self):
        pages = [{"events": [self._ev(1001), self._ev(1002)], "nextPageToken": "p2"},
                 {"events": [self._ev(1003)]}]
        n = {"i": 0}
        def fake(url, token, **kw):
            n["i"] += 1
            return 200, pages[min(n["i"] - 1, 1)]
        with mock.patch.object(Y, "http_get_json", fake):
            evs = Y.audit_query(ORG, TOK, {"types": ("message_receive",)},
                                client_uids={"1001"})
        self.assertEqual([e["userUid"] for e in evs], [1001])

    def _ev(self, uid):
        return {"eventType": "message_receive", "userUid": uid, "uniqId": "u%d" % uid,
                "mid": "M%d" % uid, "msgId": MSGID, "date": "2026-12-01T09:30:00Z"}

    def test_dedup_by_uniqid(self):
        e1 = self._ev(1001)
        e2 = dict(self._ev(1001))
        with mock.patch.object(Y, "http_get_json", self._ok([e1, e2])):
            evs = Y.audit_query(ORG, TOK, {})
        self.assertEqual(len(evs), 1)

    def test_repeat_page_token_is_error(self):
        n = {"i": 0}
        def fake(url, token, **kw):
            n["i"] += 1
            return 200, {"events": [self._ev(1)], "nextPageToken": "same"}
        with mock.patch.object(Y, "http_get_json", fake), mock.patch.object(Y.time, "sleep", lambda s: None):
            self.assertRaises(RuntimeError, Y.audit_query, ORG, TOK, {})

    def test_max_pages(self):
        def fake(url, token, **kw):
            return 200, {"events": [self._ev(1)], "nextPageToken": "more"}
        with mock.patch.object(Y, "http_get_json", fake), \
             mock.patch.object(Y, "AUDIT_MAX_PAGES", 3), \
             mock.patch.object(Y.time, "sleep", lambda s: None):
            self.assertRaises(RuntimeError, Y.audit_query, ORG, TOK, {})

    def test_http_429_retry_after(self):
        """Сц.20: HTTP 429 + Retry-After — пауза и повтор, затем успех."""
        calls, sleeps = [], []
        def fake_urlopen(req, **kw):
            calls.append(req.full_url)
            if len(calls) == 1:
                raise urllib.error.HTTPError(req.full_url, 429, "Too Many Requests",
                                             {"Retry-After": "0"}, io.BytesIO(b""))
            return FakeResp({"events": [], "nextPageToken": None})
        class FakeResp:
            def __init__(self, obj): self.b = json.dumps(obj).encode()
            def __enter__(self): return self
            def __exit__(self, *a): return False
            @property
            def status(self): return 200
            def read(self): return self.b
        with mock.patch.object(Y.urllib.request, "urlopen", fake_urlopen), \
                mock.patch.object(Y.time, "sleep", lambda s: sleeps.append(s)):
            st, d = Y.http_get_json("https://x/y", TOK)
        self.assertEqual(st, 200)
        self.assertEqual(len(calls), 2)
        self.assertTrue(sleeps)

    def test_429_error_after_max_retries(self):
        def fake_urlopen(req, **kw):
            raise urllib.error.HTTPError(req.full_url, 429, "Too Many Requests",
                                         {"Retry-After": "0"}, io.BytesIO(b""))
        with mock.patch.object(Y.urllib.request, "urlopen", fake_urlopen), \
                mock.patch.object(Y.time, "sleep", lambda s: None):
            st, d = Y.http_get_json("https://x/y", TOK, retries=2)
        self.assertEqual(st, 599)   # сеть не восстановлена -> 599 после ретраев


# ----------------------------------- экземпляры и аудит окна (сц. 3–7)
def ev(t, etype="message_receive", uid="1001", mid="M1", msgid=MSGID,
       folder=None, folder_name="", dest=None, dest_folder="",
       to="", cc="", bcc="", frm="spam@example.com", subj="Тестовое письмо"):
    # Реальный аудит: userLogin — полный email ящика; folderType — системная
    # папка (message_trash несёт "trash", message_move — папку назначения).
    if folder is None:
        folder = "trash" if etype == "message_trash" else "inbox"
    e = {"eventType": etype, "date": t, "orgId": 12345678, "userUid": uid,
         "userLogin": LOGIN_BY_UID.get(str(uid), "u%s@example.net" % uid),
         "uniqId": "%s-%s-%s" % (etype, uid, mid),
         "msgId": msgid, "mid": mid, "destMid": None,
         "folderType": folder, "folderName": folder_name,
         "subject": subj, "from": frm, "to": to, "cc": cc, "bcc": bcc}
    if etype == "message_copy":
        e["destMid"] = dest
        if dest_folder in Y.FOLDER_TYPE_MAP:
            e["destFolderType"], e["destFolderName"] = dest_folder, ""
        else:
            e["destFolderType"], e["destFolderName"] = "", dest_folder
    return e


class TestInstances(unittest.TestCase):
    def test_rule_custom_folder(self):
        """Сц.3: письмо положено правилом в пользовательскую папку."""
        evs = [ev("2026-12-01T09:30:00Z", folder="", folder_name="Заказы")]
        inst = Y.instances_in_box(evs, MSGID)
        self.assertEqual(len(inst), 1)
        self.assertEqual(inst[0]["folder"], "Заказы")
        self.assertFalse(inst[0]["purged"])

    def test_moved_after_delivery(self):
        """Сц.4: приём в INBOX, затем перемещение в Архив."""
        evs = [ev("2026-12-01T09:30:00Z"),
               ev("2026-12-01T09:35:00Z", etype="message_move", folder="archive")]
        inst = Y.instances_in_box(evs, MSGID)
        self.assertEqual(inst[0]["folder"], "Archive")

    def test_two_instances_copy(self):
        """Сц.5: оригинал + копия — два экземпляра, второй mid из destMid."""
        evs = [ev("2026-12-01T09:30:00Z"),
               ev("2026-12-01T09:36:00Z", etype="message_copy", dest="M2",
                  dest_folder="")]
        inst = Y.instances_in_box(evs, MSGID)
        self.assertEqual({i["mid"] for i in inst}, {"M1", "M2"})
        self.assertEqual(len(inst), 2)

    def test_in_trash(self):
        """Сц.6: письмо в корзине."""
        evs = [ev("2026-12-01T09:30:00Z"),
               ev("2026-12-01T09:40:00Z", etype="message_trash")]
        inst = Y.instances_in_box(evs, MSGID)
        self.assertEqual(inst[0]["folder"], "Trash")

    def test_purged(self):
        """Сц.7: письмо ранее окончательно удалено."""
        evs = [ev("2026-12-01T09:30:00Z"),
               ev("2026-12-01T10:00:00Z", etype="message_trash"),
               ev("2026-12-01T11:00:00Z", etype="message_purge")]
        inst = Y.instances_in_box(evs, MSGID)
        self.assertTrue(inst[0]["purged"])
        self.assertIsNone(inst[0]["folder"])

    def test_copy_dest_folder_unknown(self):
        evs = [ev("2026-12-01T09:30:00Z"),
               ev("2026-12-01T09:36:00Z", etype="message_copy", dest="M2")]
        inst = Y.instances_in_box(evs, MSGID)
        copy = [i for i in inst if i["mid"] == "M2"][0]
        self.assertIsNone(copy["folder"])


# -------------------------------------------- INTERNALDATE и скан (сц. 14–17)
class TestDatesAndFetch(unittest.TestCase):
    def test_idate_single_digit_day(self):
        """Сц.15: '1-Dec-2026' (без ведущего нуля) разбирается и приводится к '01-Dec-2026'."""
        dt = Y.parse_internaldate("1-Dec-2026 00:30:00 +0300")
        self.assertEqual(dt, datetime(2026, 11, 30, 21, 30, tzinfo=timezone.utc))
        self.assertEqual(Y.idate_msk_day(dt), "01-Dec-2026")
        self.assertIn("01-Dec-2026", Y.day_span("30-Nov-2026", "02-Dec-2026"))

    def test_fetch_uid_after_header(self):
        """Сц.16: UID приходит ПОСЛЕ заголовка в составном FETCH-ответе."""
        conn = FakeIMAP({"INBOX": {"5": L(5)}})
        conn.select("INBOX")
        conn.uid_after_header = True
        items, partial = Y.fetch_detail(conn, ["5"])
        self.assertFalse(partial)
        self.assertEqual(items[0]["uid"], "5")
        self.assertEqual(items[0]["mid"], MSGID)
        self.assertIn("Seen", items[0]["flags"])

    def test_fetch_empty_is_partial(self):
        """Сц.14: пустой FETCH не считается достоверным отсутствием."""
        conn = FakeIMAP({"INBOX": {"5": L(5)}})
        conn.select("INBOX")
        i1, p1 = Y.fetch_detail(conn, ["5"])
        self.assertTrue(i1 and not p1)
        conn2 = FakeIMAP({"INBOX": {"5": L(5)}}, fetch_fail=99)
        conn2.select("INBOX")
        i3, p3 = Y.fetch_detail(conn2, ["5"])
        self.assertTrue(p3 and not i3)

    def test_same_subject_other_message(self):
        """Сц.17: другое письмо с той же темой не попадает в результат."""
        box = {"1": L(1, msgid="<other@example.net>"), "2": L(2, msgid=MSGID)}
        conn = FakeIMAP({"INBOX": box})
        hits, complete, uv, err = Y.search_folder_instances(
            conn, "INBOX", MSGID, "01-Dec-2026", "02-Dec-2026", "Тестовое письмо")
        self.assertTrue(complete)
        self.assertEqual([h["uid"] for h in hits], ["2"])


class TestSearchFolder(unittest.TestCase):
    def test_search_error_falls_to_scan(self):
        """Сц.8: SEARCH отказывает — FETCH-скан находит письмо."""
        conn = FakeIMAP({"INBOX": {"7": L(7)}},
                        errors={"SEARCH": imaplib.IMAP4.error("NO SEARCH failed")})
        hits, complete, uv, err = Y.search_folder_instances(
            conn, "INBOX", MSGID, "01-Dec-2026", "02-Dec-2026", "Тестовое письмо")
        self.assertTrue(complete)
        self.assertEqual([h["uid"] for h in hits], ["7"])

    def test_scan_max_stop_is_incomplete(self):
        conn = FakeIMAP({"INBOX": {str(i): L(i, msgid="<n@example.net>") for i in range(1, 11)}}, errors={"SEARCH": imaplib.IMAP4.error("NO backend")})
        with mock.patch.object(Y, "SCAN_MAX", 5):
            hits, complete, uv, err = Y.search_folder_instances(
                conn, "INBOX", MSGID, "01-Dec-2026", "02-Dec-2026", "Тестовое письмо")
        self.assertFalse(complete)
        self.assertIn("лимит скана", err)

    def test_budget_deadline(self):
        conn = FakeIMAP({"INBOX": {str(i): L(i, msgid="<n@example.net>") for i in range(1, 30)}})
        deadline = time.time() - 1   # бюджет уже исчерпан
        hits, complete, uv, err = Y.search_folder_instances(
            conn, "INBOX", MSGID, "01-Dec-2026", "02-Dec-2026", "Тестовое письмо",
            deadline=deadline)
        self.assertFalse(complete)
        self.assertIn("бюджет", err)

    def test_select_error_not_counted_checked(self):
        """Сц.9: SELECT/EXAMINE не удался — папка НЕ считается проверенной."""
        conn = FakeIMAP({"INBOX": {"7": L(7)}},
                        errors={"SELECT": imaplib.IMAP4.error("NO mailbox locked")})
        hits, complete, uv, err = Y.search_folder_instances(
            conn, "INBOX", MSGID, "01-Dec-2026", "02-Dec-2026", "Тестовое письмо")
        self.assertFalse(complete)
        self.assertEqual(hits, [])
        self.assertIn("EXAMINE", err)

    def test_utf8_subject_literal_method1(self):
        """Метод 1: SUBJECT через литерал UTF-8 (кириллица) находит письмо."""
        conn = FakeIMAP({"INBOX": {"3": L(3, subject="Прилёт счёта #123")}})
        conn.select("INBOX")
        uids, err = Y.search_candidates(conn, "01-Dec-2026", "02-Dec-2026", "счёта")
        self.assertEqual(uids, [b'3'])


# ------------------------------------------------------------ удаление (сц. 12–19)
def mk_card(idate="01-Dec-2026 12:30:00 +0300", msgid=MSGID):
    return {"msgid": msgid, "sender_email": "spam@example.com",
            "subject": "Тестовое письмо", "idate": Y.parse_internaldate(idate)}


class TestDeleteInstance(unittest.TestCase):
    def test_deleted(self):
        conn = FakeIMAP({"INBOX": {"5": L(5)}})
        st, r = Y.delete_instance(conn, "INBOX", "5", 1712345678, mk_card(), False)
        self.assertEqual(st, "DELETED")
        self.assertNotIn("5", conn.folders["INBOX"])

    def test_uidvalidity_changed(self):
        """Сц.12: UIDVALIDITY изменился — старый UID запрещён, нужен повторный поиск."""
        conn = FakeIMAP({"INBOX": {"5": L(5)}}, reselect_uv=999)
        st, r = Y.delete_instance(conn, "INBOX", "5", 1712345678, mk_card(), False)
        self.assertEqual(st, "RETRY_SEARCH")
        self.assertIn("UIDVALIDITY", r)
        self.assertNotIn(("INBOX", "5"), conn.expunged)

    def test_no_uidvalidity(self):
        """Сц.13: UIDVALIDITY недоступен — удаление запрещено."""
        conn = FakeIMAP({"INBOX": {"5": L(5)}}, uv_given=False)
        st, r = Y.delete_instance(conn, "INBOX", "5", None, mk_card(), False)
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("UIDVALIDITY", r)

    def test_dry_run_with_yes(self):
        """Сц.18: --dry-run вместе с --yes — ничего не меняется."""
        conn = FakeIMAP({"INBOX": {"5": L(5)}})
        st, r = Y.delete_instance(conn, "INBOX", "5", 1712345678, mk_card(), True)
        self.assertEqual(st, "DRY_RUN")
        self.assertEqual(conn.expunged, [])
        self.assertEqual(conn.stored, [])

    def test_other_deleted_letters_untouched(self):
        """Сц.19: чужие письма с флагом \\Deleted не выталкиваются."""
        conn = FakeIMAP({"INBOX": {"5": L(5), "6": L(6, flags=r"\\Deleted")}})
        st, r = Y.delete_instance(conn, "INBOX", "5", 1712345678, mk_card(), False)
        self.assertEqual(st, "DELETED")
        self.assertEqual(conn.expunged, [("INBOX", "5")])
        self.assertIn("6", conn.folders["INBOX"])

    def test_no_uidplus_refuses(self):
        conn = FakeIMAP({"INBOX": {"5": L(5)}}, caps=("IMAP4REV1",))
        st, r = Y.delete_instance(conn, "INBOX", "5", 1712345678, mk_card(), False)
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("UIDPLUS", r)

    def test_mid_mismatch_refuses(self):
        conn = FakeIMAP({"INBOX": {"5": L(5, msgid="<other@example.net>")}})
        st, r = Y.delete_instance(conn, "INBOX", "5", 1712345678, mk_card(), False)
        self.assertEqual(st, "DELETE_FAILED")
        self.assertIn("З\u0410\u041F\u0420\u0415\u0429\u0415\u041D\u041E", r)


# ------------------------------------------------------- process_box (сц. 9–12)
ANCHOR_DT = datetime(2026, 12, 1, 9, 30, tzinfo=timezone.utc)


class TestProcessBox(unittest.TestCase):
    def _run(self, rec, fake, yes=True, dry_run=False, ext=False,
             reconnect=None, input_ans="n"):
        rec = mkrec(rec["email"], rec["uid"], rec["instances"], **{k: v for k, v in rec.items()
                      if k not in ("email", "uid", "instances")})
        def _reconnect(ctx):
            ctx["conn"] = reconnect
        with mock.patch.object(Y, "connect_box",
                               return_value={"conn": fake, "token": "T", "user": rec["email"],
                                             "env": ENV}), \
                mock.patch.object(Y, "extended_audit", mock.Mock(side_effect=None)), \
                mock.patch.object(Y.time, "sleep", lambda s: None), \
                mock.patch.object(Y, "imap_reconnect", _reconnect), \
                mock.patch("builtins.input", return_value=input_ans):
            res = Y.process_box(rec, ORG, TOK, ENV, MSGID, "spam@example.com",
                                "Тестовое письмо", ANCHOR_DT, yes, dry_run)
        return rec, res

    def test_found_in_audit_folder_and_deleted(self):
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX")]}
        fake = FakeIMAP({"INBOX": {"5": L(5)}, "Sent": {}})
        rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_DELETED)
        self.assertEqual(fake.expunged, [("INBOX", "5")])

    def test_user_declined(self):
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX")]}
        fake = FakeIMAP({"INBOX": {"5": L(5)}})
        rec, res = self._run(rec, fake, yes=False)
        self.assertEqual(res, Y.R_DECLINED)
        self.assertEqual(fake.expunged, [])

    def test_select_error_is_incomplete(self):
        """Сц.9: ошибка EXAMINE — папка не считается проверенной."""
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX")]}
        fake = FakeIMAP({"INBOX": {"5": L(5)}},
                        errors={"SELECT": imaplib.IMAP4.error("NO mailbox locked")})
        rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_INCOMPLETE)
        self.assertNotIn("INBOX", rec["checked"])

    def test_connection_reset_reconnects_once(self):
        """Сц.10: обрыв соединения — одно переподключение, затем успех."""
        bad = FakeIMAP({"INBOX": {"5": L(5)}}, errors={"FETCH": ConnectionResetError()})
        good = FakeIMAP({"INBOX": {"5": L(5)}})
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX")]}
        rec, res = self._run(rec, bad, reconnect=good)
        self.assertEqual(res, Y.R_DELETED)
        self.assertEqual(good.expunged, [("INBOX", "5")])

    def test_budget_exceeded(self):
        """Сц.11 (часть): превышение бюджета ящика — неполная проверка."""
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX")]}
        fake = FakeIMAP({"INBOX": {"5": L(5)}})
        with mock.patch.object(Y, "BOX_BUDGET", 0):
            rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_INCOMPLETE)

    def test_uidvalidity_change_retry_search(self):
        """Сц.12 (e2e): смена UIDVALIDITY — один повторный поиск, затем удаление."""
        fake = FakeIMAP({"INBOX": {"5": L(5)}}, reselect_uv=999)
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX")]}
        rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_DELETED)
        self.assertEqual(fake.expunged, [("INBOX", "5")])

    def test_no_uidvalidity_is_delete_error(self):
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX")]}
        fake = FakeIMAP({"INBOX": {"5": L(5)}}, uv_given=False)
        rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_DEL_ERR)

    def test_purged_only(self):
        """Сц.7 (e2e): все экземпляры уже удалены — IMAP не тревожим."""
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "INBOX", purged=True)]}
        fake = FakeIMAP({"INBOX": {"5": L(5)}})
        rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_PURGED)
        self.assertEqual(fake.expunged, [])

    def test_custom_rule_folder_found(self):
        """Сц.3 (e2e): письмо в папке 'Заказы' — поиск по аудиту находит её."""
        rec = {"email": "a@example.com", "uid": "1001", "instances": [instance("M1", "Заказы")]}
        fake = FakeIMAP({"INBOX": {}, "Заказы": {"5": L(5)}})
        rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_DELETED)
        self.assertEqual(fake.expunged, [("Заказы", "5")])

    def test_two_instances_two_hits(self):
        """Сц.5 (e2e): оригинал + копия в разных папках — два экземпляра."""
        rec = {"email": "a@example.com", "uid": "1001",
               "instances": [instance("M1", "INBOX"), instance("M2", "Заказы")]}
        fake = FakeIMAP({"INBOX": {"5": L(5)}, "Заказы": {"7": L(7)}})
        rec, res = self._run(rec, fake)
        self.assertEqual(res, Y.R_DELETED)
        self.assertEqual(len(rec["hits"]), 2)

    def test_imap_op_reconnect_once(self):
        bad = FakeIMAP({"INBOX": {"5": L(5)}}, errors={"FETCH": ConnectionResetError()})
        good = FakeIMAP({"INBOX": {"5": L(5)}})
        ctx = {"conn": bad, "user": "a@example.com", "env": ENV}
        with mock.patch.object(Y, "imap_reconnect", lambda c: c.__setitem__("conn", good)), \
                mock.patch.object(Y.time, "sleep", lambda s: None):
            hits, complete, uv, err = Y.imap_op(
                ctx, Y.search_folder_instances, "INBOX", MSGID,
                "01-Dec-2026", "02-Dec-2026", "Тестовое письмо", None)
        self.assertEqual([h["uid"] for h in hits], ["5"])


# ----------------------------------------- получатели (сц. 1, 2)
class TestCollectRecipients(unittest.TestCase):
    def _dmaps(self):
        dmap, dcanon = {}, {}
        for u in USERS:
            dmap[u["email"]] = u["id"]
            for a in u.get("aliases", []):
                dmap[a.lower()] = u["id"]
            dcanon[u["id"]] = u["email"]
        return dmap, dcanon

    def _run(self, sender_uid, events):
        captured = []
        def fake_audit(org, token, params, client_uids=None, client_types=None):
            captured.append(params)
            return events
        dmap, dcanon = self._dmaps()
        anchor = {"msgId": MSGID, "date": "2026-12-01T09:30:00Z", "from": "spam@example.com"}
        sends = [e for e in events if e.get("eventType") == "mailbox_send"]
        groups = {MSGID: sends} if sender_uid else None
        with mock.patch.object(Y, "audit_query", fake_audit):
            recs, external, skipped = Y.collect_recipients(
                ORG, TOK, anchor, groups or {}, MSGID, ANCHOR_DT, "spam@example.com",
                sender_uid, dmap, dcanon, set(), set())
        return recs, external, skipped, captured

    def test_external_sender(self):
        """Сц.1: внешний отправитель — получатели из приёмов по Message-ID."""
        events = [ev("2026-12-01T09:30:00Z", uid="1001"),
                  ev("2026-12-01T09:31:00Z", uid=1002),
                  ev("2026-12-01T09:32:00Z", uid="1001", etype="message_move",
                     folder="archive")]
        recs, external, skipped, cap = self._run(None, events)
        self.assertEqual(set(recs), {"1001", "1002"})   # int 1002 -> строка "1002"
        self.assertEqual(recs["1001"]["folder"], "Archive")   # учтено перемещение
        self.assertFalse(cap[0].get("includeUids"))  # без includeUids: получателей ещё нет

    def test_internal_to_cc_bcc(self):
        """Сц.2: внутренний отправитель — To/CC/Bcc + каталог; Bcc-получатель
        без события приёма всё равно в списке (INBOX — предположение)."""
        send = {"eventType": "mailbox_send", "date": "2026-12-01T09:29:58Z",
                "userUid": 2000, "msgId": MSGID, "mid": "M0",
                "from": "sender@example.com", "subject": "Тестовое письмо",
                "to": "a@example.com, ext@example.net", "cc": "b@example.com", "bcc": "c@example.com",
                "uniqId": "s1", "userLogin": "sender"}
        events = [ev("2026-12-01T09:30:00Z", uid="1001"),
                  ev("2026-12-01T09:30:05Z", uid="1002")]
        recs, external, skipped, cap = self._run("2000", events + [send])
        self.assertEqual(set(recs), {"1001", "1002", "1003"})
        self.assertEqual(external, ["ext@example.net"])
        self.assertEqual(recs["1003"]["folder_guess"], True)
        self.assertEqual(set(cap[-1]["includeUids"]), {"1001", "1002", "1003"})

    def test_skip_list(self):
        send = {"eventType": "mailbox_send", "date": "2026-12-01T09:29:58Z",
                "userUid": 2000, "msgId": MSGID, "mid": "M0",
                "from": "sender@example.com", "subject": "Тестовое письмо",
                "to": "a@example.com", "cc": "b@example.com", "bcc": "",
                "uniqId": "s1", "userLogin": "sender"}
        events = [ev("2026-12-01T09:30:00Z", uid="1001")]
        dmap, dcanon = self._dmaps()
        anchor = {"msgId": MSGID, "date": "2026-12-01T09:30:00Z"}
        with mock.patch.object(Y, "audit_query", lambda *a, **kw: events):
            recs, external, skipped = Y.collect_recipients(
                ORG, TOK, anchor, {MSGID: [send]}, MSGID, ANCHOR_DT, "spam@example.com",
                "2000", dmap, dcanon, {"b@example.com"}, {"1001"})
        self.assertEqual(recs, {})
        self.assertEqual(set(skipped), {"a@example.com", "b@example.com"})


# ------------------------------------------------------- finish_box и отчёты
class TestFinishBox(unittest.TestCase):
    def test_merge_priority_declined_over_deleted(self):
        rec = mkrec("a@example.com", "1001", [instance(), instance()])
        rec["hits"] = [{"res": Y.R_DECLINED}, {"res": Y.R_DELETED}]
        self.assertEqual(Y.finish_box(rec), Y.R_DECLINED)

    def test_not_found_after_full_check(self):
        rec = mkrec("a@example.com", "1001", [instance()])
        rec["folders"] = [("INBOX", False)]
        self.assertEqual(Y.finish_box(rec), Y.R_NOT_FOUND)

    def test_search_error_not_notfound(self):
        """Ошибки поиска НЕ превращаются в «не найдено»."""
        rec = mkrec("a@example.com", "1001", [instance()])
        rec["incomplete"].add(("INBOX", "SEARCH: Backend error"))
        self.assertEqual(Y.finish_box(rec), Y.R_INCOMPLETE)

    def test_imap_error(self):
        rec = mkrec("a@example.com", "1001", [instance()])
        rec["imap_err"] = "EOF"
        self.assertEqual(Y.finish_box(rec), Y.R_IMAP_ERR)

    def test_unknown_delete_result(self):
        rec = mkrec("a@example.com", "1001", [instance()])
        rec["hits"] = [{"res": Y.R_DEL_UNKNOWN}]
        self.assertEqual(Y.finish_box(rec), Y.R_DEL_UNKNOWN)


class TestMainFlow(unittest.TestCase):
    def test_error_produces_partial_report_and_exit_1(self):
        """Сц.21: необработанная ошибка — ненулевой exit code и промежуточный отчёт."""
        dmap, dcanon = TestCollectRecipients._dmaps(self)
        recs = {"1001": mkrec("a@example.com", "1001", [instance()])}
        with mock.patch.dict("os.environ", {"Y360_AUDIT_TOKEN": TOK, "Y360_ORG": ORG}, clear=False), \
                mock.patch.object(Y, "directory_map", return_value=(dmap, dcanon)), \
                mock.patch.object(Y, "find_anchor",
                                  return_value=({"msgId": MSGID, "date": "2026-12-01T09:30:00Z",
                                                 "from": "spam@example.com"}, {})), \
                mock.patch.object(Y, "collect_recipients", return_value=(recs, [], [])), \
                mock.patch.object(Y, "imap_stage", mock.Mock(side_effect=RuntimeError("boom"))), \
                mock.patch.object(Y.time, "sleep", lambda s: None), \
                mock.patch("builtins.input", return_value="x"):
            buf = io.StringIO()
            with mock.patch("sys.stdout", buf):
                rc = Y.main(["--from", "spam@example.com", "--start", "2026-12-01 09:20",
                             "--end", "2026-12-01 09:40", "--subject", "Тестовое письмо",
                             "--yes"])
        self.assertEqual(rc, 1)
        self.assertIn("ПРОМЕЖУТОЧНЫЙ ОТЧЁТ", buf.getvalue())

    def test_no_audit_token_exits_1(self):
        with mock.patch.dict("os.environ", {"Y360_AUDIT_TOKEN": "", "Y360_ORG": ORG}, clear=False):
            buf = io.StringIO()
            with mock.patch("sys.stdout", buf):
                rc = Y.main(["--from", "a@example.com", "--start", "2026-12-01 09:20",
                             "--end", "2026-12-01 09:40", "--subject", "т"])
        self.assertEqual(rc, 1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
