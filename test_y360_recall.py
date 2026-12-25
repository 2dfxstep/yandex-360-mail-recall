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
        self.assertIn("Seen", items[0]["fla