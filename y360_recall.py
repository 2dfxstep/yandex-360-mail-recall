#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
y360_recall.py v2.3 — отзыв письма: аудит-лог Яндекс 360 + IMAP-удаление.

Этапы:
 1. Поиск: параметры --from/--start/--end/--subject (или интерактив) -> каталог ->
    тип отправителя -> якорное событие письма (message_receive / mailbox_send).
 2. Идентификация: точный Message-ID -> список получателей -> проверка по каталогу.
 3. Аудит: история каждого ящика (includeUids, afterDate = якорь −3 мин) ->
    последнее состояние (purge/trash/move/copy/spam, прочитано/не прочитано) и папка.
 4. IMAP: поиск по Message-ID в последней папке аудита; не найдено — перебор
    остальных папок (кроме проверенной) с явной пометкой о неверной работе.
 5. Удаление: повторная проверка Message-ID и даты -> подтверждение [y/N] ->
    адресное UID EXPUNGE (UIDPLUS). Никаких CLOSE и общего EXPUNGE:
    CLOSE и EXPUNGE без UID удаляют ВСЕ письма с флагом \\Deleted в папке.
 6. Отчёт: статистика (найдено/удалено/отказ/не найдено/ошибки) в process_log.txt.

SKIP-ящики: Y360_RECALL_SKIP_EMAILS в .env — список через запятую (например
archive@example.com). Такие ящики не участвуют в этапе 4 (их uid не входит в запрос
аудита), не показываются в СТАТИСТИКЕ и не ищутся в IMAP.

Безопасность: --yes не обходит проверки (несколько якорей, несовпадение Message-ID,
расхождение даты с аудитом, отсутствие UIDPLUS) — при этих условиях удаление
запрещено или требует ручного подтверждения оператора.
"""

import argparse
import base64
import email
import email.header
import imaplib
import json
import os
import re
import ssl
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone

VERSION = "2.3"
RECONN_TRIES = 3     # попыток на IMAP-операцию (1 первичная + реконнекты)
RECONN_PAUSE = 3     # сек между переподключениями
SOCK_EXC = (imaplib.IMAP4.abort, ssl.SSLError, ConnectionError, OSError, EOFError)
TAIL_BATCH = 500     # писем на партию при хвостовом скане
TAIL_STALE = 2       # партий подряд без писем нужного дня — стоп
TAIL_MAX = 200000    # максимум просмотренных писем за один скан
TAIL_BIG_BOX = 50000 # ящики с UIDNEXT больше — «большие»: пустой SEARCH не доверяем
ENV_SKIP = "Y360_RECALL_SKIP_EMAILS"
AUDIT_API = "https://api360.yandex.net/security/v1/org/{org}/audit_log/mail"
DIR_API_OLD = "https://api360.yandex.net/directory/v1/org/{org}/users?perPage=1000&page={page}"
DIR_API_NEW = "https://cloud-api.yandex.net/v1/directory/organizations/{org}/users?limit=1000&offset={offset}"
TOKEN_URL = "https://oauth.yandex.ru/token"
IMAP_HOST = "imap.yandex.com"
IMAP_PORT = 993
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
MSK = timezone(timedelta(hours=3))
ENV_KEYS = ("Y360_AUDIT_TOKEN", "YANDEX_SERVICE_APP_ID", "YANDEX_SERVICE_APP_SECRET", "Y360_ORG")

TOKEN_CACHE = {}          # email -> (token, получен_в, expires_in)
TOKEN_TTL_MIN = 55        # обновлять токен раньше истечения часа
_LOG_PATH = None

AUDIT_FOLDER_ALIASES = {
    "входящие": "INBOX", "inbox": "INBOX",
    "корзина": "Trash", "trash": "Trash",
    "спам": "Spam", "spam": "Spam",
    "отправленные": "Sent", "sent": "Sent",
    "черновики": "Drafts", "drafts": "Drafts",
}


# ---------------------------------------------------------------- логирование
def script_dir():
    return os.path.dirname(os.path.abspath(__file__))


def log(msg):
    stamp = datetime.now(MSK).strftime("%Y-%m-%d %H:%M:%S")
    line = "%s | %s" % (stamp, msg)
    print(line)
    if _LOG_PATH:
        try:
            with open(_LOG_PATH, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except OSError as e:
            print("! не удалось дописать лог: %s" % e)


def load_env():
    env = {}
    for path in (os.path.join(script_dir(), ".env"), os.path.join(os.getcwd(), ".env")):
        if not os.path.isfile(path):
            continue
        try:
            with open(path, encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if not line or line.startswith("#") or "=" not in line:
                        continue
                    k, _, v = line.partition("=")
                    env.setdefault(k.strip(), v.strip().strip("'\""))
        except OSError as e:
            log("! .env не прочитан (%s): %s" % (path, e))
    return env


# ------------------------------------------------------------------- время
def parse_msk(s):
    """'2026-12-18 15:22' -> datetime (МСК). Пустая дата (без времени) = 00:00."""
    s = (s or "").strip()
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).replace(tzinfo=MSK)
        except ValueError:
            pass
    raise ValueError("не понял время: %r (нужно ГГГГ-ММ-ДД ЧЧ:ММ)" % s)


def iso_utc(dt):
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def parse_iso(s):
    """ISO-дата аудита (учитывая миллисекунды и Z) -> datetime UTC-aware."""
    raw = (s or "").strip()
    m = re.match(r"(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})(?:\.\d+)?(Z|[+-]\d{2}:?\d{2})?$", raw)
    if not m:
        raise ValueError("не понял ISO-дату: %r" % raw)
    dt = datetime.strptime(m.group(1), "%Y-%m-%dT%H:%M:%S").replace(tzinfo=timezone.utc)
    off = m.group(2)
    if off and off != "Z":
        o = off.replace(":", "")
        sign = 1 if o[0] == "+" else -1
        dt -= sign * timedelta(hours=int(o[1:3]), minutes=int(o[3:5]))
    return dt


def msk_str(iso):
    try:
        return parse_iso(iso).astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return iso or "—"


# ------------------------------------------------------------------- HTTP
def http_get_json(url, token, retries=5, timeout=35):
    ctx = ssl.create_default_context()
    for attempt in range(retries):
        try:
            req = urllib.request.Request(url, headers={"Authorization": "OAuth " + token})
            with urllib.request.urlopen(req, context=ctx, timeout=timeout) as resp:
                return resp.status, json.load(resp)
        except urllib.error.HTTPError as e:
            e.read()
            if e.code in (429, 500, 502, 503, 504):
                time.sleep(min(2.0 * (attempt + 1), 9))
                continue
            return e.code, {}
        except Exception:
            time.sleep(1.5)
    return 599, {}


def http_post(url, data):
    ctx = ssl.create_default_context()
    req = urllib.request.Request(url, data=data,
                                 headers={"Content-Type": "application/x-www-form-urlencoded"})
    with urllib.request.urlopen(req, context=ctx, timeout=35) as resp:
        return json.load(resp)


# ------------------------------------------------------- аудит-лог (API 360)
SEGMENT_MIN = 45 * 60   # максимальный сегмент окна этапа 4, сек
SEG_OVERLAP = 2         # перекрытие сегментов, сек (дубли снимаются по uniqId)
MAX_AUDIT_THREADS = 6   # одновременных запросов к аудиту


def audit_fetch_windowed(org, token, q_base, after_iso, before_iso):
    """События за окно [after, before] — сегментами по времени <= SEGMENT_MIN
    параллельными потоками (аудит-лог медленный на больших окнах; границу
    сегментов перекрываем на SEG_OVERLAP сек, дубли снимаются по uniqId).
    Если окно уже SEGMENT_MIN — один запрос, прежнее поведение."""
    after_dt, before_dt = parse_iso(after_iso), parse_iso(before_iso)
    total = (before_dt - after_dt).total_seconds()
    if total <= SEGMENT_MIN:
        return audit_fetch(org, token, "%s&afterDate=%s&beforeDate=%s"
                           % (q_base, urllib.parse.quote(after_iso), urllib.parse.quote(before_iso)))
    segs = []
    start = after_dt
    while start < before_dt:
        end = min(start + timedelta(seconds=SEGMENT_MIN + SEG_OVERLAP), before_dt)
        segs.append((start, end))
        start = end
    log("  Окно %d мин > %d мин — сегментов: %d, запросы параллельно (до %d потоков)"
        % (total // 60, SEGMENT_MIN // 60, len(segs), min(MAX_AUDIT_THREADS, len(segs))))
    results = [None] * len(segs)
    errors = []

    def worker(i, s, e):
        q = "%s&afterDate=%s&beforeDate=%s" % (q_base, urllib.parse.quote(iso_utc(s)), urllib.parse.quote(iso_utc(e)))
        results[i] = audit_fetch(org, token, q)

    with ThreadPoolExecutor(max_workers=min(MAX_AUDIT_THREADS, len(segs))) as ex:
        futs = {ex.submit(worker, i, s, e): (i, s, e) for i, (s, e) in enumerate(segs)}
        for fut in as_completed(futs):
            i, s, e = futs[fut]
            try:
                fut.result()
            except Exception as wex:
                errors.append((i, wex))
                continue
            s_msk, e_msk = msk_str(iso_utc(s)), msk_str(iso_utc(e))
            span = ("%s—%s" % (s_msk[11:16], e_msk[11:16])) if s_msk[:10] == e_msk[:10] \
                else ("%s—%s" % (s_msk[:16], e_msk[:16]))
            log("  Сегмент %d/%d %s: %d событий"
                % (i + 1, len(segs), span, len(results[i])))
    if errors:
        i, wex = errors[0]
        log("  ! Сегмент %d завершился ошибкой: %s" % (i + 1, str(wex)[:120]))
        raise wex
    events, seen = [], set()
    for i in range(len(segs)):
        for e in (results[i] or []):
            key = (e.get("uniqId")
                   or (e.get("eventType"), e.get("date"), e.get("userLogin"), e.get("mid")))
            if key in seen:
                continue
            seen.add(key)
            events.append(e)
    return events


def audit_fetch(org, token, q):
    """GET audit_log/mail с пагинацией до конца (без лимита страниц);
    дедуп событий по uniqId; защита от зацикливания на повторяющемся pageToken."""
    ev, tok, pages, seen_toks = [], None, 0, set()
    while True:
        pages += 1
        if tok:
            if tok in seen_toks:
                log("! аудит: сервер повторяет pageToken — останавливаюсь (прочитано страниц: %d)" % pages)
                break
            seen_toks.add(tok)
        url = AUDIT_API.format(org=org) + q + (("&pageToken=" + urllib.parse.quote(tok)) if tok else "")
        st, d = http_get_json(url, token)
        if st != 200:
            raise RuntimeError("audit API HTTP %s (страница %d)" % (st, pages))
        for e in d.get("events", []):
            ev.append(e)
        tok = d.get("nextPageToken")
        if not tok:
            break
        time.sleep(0.05)
    uniq, out = set(), []
    for e in ev:
        key = e.get("uniqId") or (e.get("eventType"), e.get("userLogin"), e.get("date"), e.get("mid"))
        if key in uniq:
            continue
        uniq.add(key)
        out.append(e)
    return out


def _users_to_map(items):
    got = {}
    for u in items:
        em = ((u.get("email") or "") or (u.get("default_email") or "")).lower()
        if em:
            got[em] = u.get("id")
    return got


def directory_map(org, token, max_pages=10):
    """email -> числовой id. Fail-closed: при ошибке API возвращает None
    (не путать с пустым каталогом!). Старый endpoint основной (живой, ответ users),
    новый cloud-api — fallback (ответ items, пагинация limit/offset)."""
    # --- основной (старый) endpoint
    got, page = {}, 1
    ok = True
    while page <= max_pages:
        st, d = http_get_json(DIR_API_OLD.format(org=org, page=page), token)
        if st != 200:
            log("! каталог (api360) недоступен (HTTP %s)" % st)
            ok = False
            break
        users = d.get("users", []) or []
        got.update(_users_to_map(users))
        if len(users) < 1000:
            ok = True
            break
        page += 1
    else:
        ok = False
        log("! каталог: достигнут лимит страниц (%d)" % max_pages)
    if ok:
        return got
    # --- fallback: новый cloud-api endpoint
    log("Пробую fallback: cloud-api.yandex.net/v1/directory ...")
    got, offset = {}, 0
    while offset < 10000:
        st, d = http_get_json(DIR_API_NEW.format(org=org, offset=offset), token)
        if st != 200:
            log("! каталог недоступен (HTTP %s) — останавливаю работу: неизвестно, "
                "кто внутренний пользователь" % st)
            return None
        items = d.get("items", []) or []
        got.update(_users_to_map(items))
        total = d.get("total")
        offset += len(items)
        if not items or (total is not None and offset >= total):
            break
    if not got:
        log("! каталог вернул 0 пользователей — останавливаю работу")
        return None
    return got


# ------------------------------------------------------------ token-exchange
def service_token(app_id, app_secret, user_email, retries=4):
    key = user_email.lower()
    cached = TOKEN_CACHE.get(key)
    if cached:
        tok, ts, exp = cached
        if time.time() - ts < min(TOKEN_TTL_MIN * 60, (exp or 3600) - 300):
            return tok
    data = urllib.parse.urlencode({
        "grant_type": "urn:ietf:params:oauth:grant-type:token-exchange",
        "client_id": app_id,
        "client_secret": app_secret,
        "subject_token": user_email,
        "subject_token_type": "urn:yandex:params:oauth:token-type:email",
    }).encode()
    last_err = None
    for attempt in range(retries):
        try:
            d = http_post(TOKEN_URL, data)
            tok = d.get("access_token")
            if not tok:
                raise RuntimeError("в ответе нет access_token")
            TOKEN_CACHE[key] = (tok, time.time(), int(d.get("expires_in") or 3600))
            return tok
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "replace")[:300]
            if e.code in (429, 500, 502, 503, 504):
                last_err = "HTTP %s: %s" % (e.code, body)
                time.sleep(min(2.0 * (attempt + 1), 9))
                continue
            raise RuntimeError("token-exchange HTTP %s: %s" % (e.code, body))
        except Exception as e:
            last_err = str(e)
            time.sleep(1.5)
    raise RuntimeError("token-exchange не удался: %s" % last_err)


# --------------------------------------------------------------- IMAP-часть
def decode_mod_utf7(name):
    """IMAP modified UTF-7 -> читаемый текст."""
    def dec(m):
        s = m.group(1)
        if s.endswith("-"):
            s = s[:-1]
        if not s:
            return "&"
        try:
            b = s.replace(",", "/") + "=" * (-len(s) % 4)
            return base64.b64decode(b).decode("utf-16-be")
        except Exception:
            return m.group(0)
    return re.sub(r"&([A-Za-z0-9+,]*-?)", dec, name)


def xoauth2_string(user, token):
    return "user=%s\x01auth=Bearer %s\x01\x01" % (user, token)


def imap_connect(user, token, timeout=180):
    # таймаут должен действовать на ВСЕ операции (SELECT/SEARCH больших папок
    # занимают минуты), а не только на установку соединения; conn.timeout после
    # конструктора imaplib не применяет, нужен settimeout на живом сокете
    try:
        conn = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=timeout)
    except TypeError:
        conn = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT)
    try:
        conn.sock.settimeout(timeout)
    except Exception:
        pass
    conn.authenticate("XOAUTH2", lambda x: xoauth2_string(user, token).encode())
    return conn


def imap_reconnect(box, reason):
    """Обрыв соединения (socket/SSL): пересоздаём соединение в box["conn"]."""
    try:
        box["conn"].shutdown()
    except Exception:
        pass
    box["conn"] = imap_connect(box["user"], box["token"])


def imap_retry(box, func, *a, **kw):
    """IMAP-операция с авто-переподключением при socket/SSL обрывах.
    SELECT/SEARCH/FETCH/EXPUNGE(uid) безопасно повторять с начала: после обрыва
    соединение пересоздаётся и операция выполняется заново (до RECONN_TRIES раз)."""
    for attempt in range(RECONN_TRIES):
        try:
            return func(box["conn"], *a, **kw)
        except SOCK_EXC as e:
            if attempt == RECONN_TRIES - 1:
                raise
            log("  ! соединение оборвалось (%s) — переподключаюсь к %s (%d/%d)"
                % (str(e)[:80], box["user"], attempt + 1, RECONN_TRIES - 1))
            time.sleep(RECONN_PAUSE)
            imap_reconnect(box, str(e)[:80])
    return None


def list_folders(conn):
    """Список имен папок (raw, modified UTF-7)."""
    typ, data = conn.list()
    if typ != "OK" or not data:
        return []
    folders = []
    for line in data:
        if line is None:
            continue
        line = line.decode("utf-8", "replace") if isinstance(line, bytes) else str(line)
        m = re.search(r'(?:\"((?:[^\"\\]|\\.)*)\"|(\S+))\s*$', line)
        name = m.group(1) if (m and m.group(1) is not None) else (m.group(2) if m else line.split()[-1])
        folders.append(name.replace('\\"', '"').replace("\\\\", "\\"))
    return folders


def decode_hdr(raw):
    if raw is None:
        return ""
    try:
        out = ""
        for txt, enc in email.header.decode_header(raw):
            out += txt.decode(enc or "utf-8", "replace") if isinstance(txt, bytes) else txt
        return out
    except Exception:
        return str(raw)


def match_audit_folder(audit_name, folders):
    """Папка из аудита -> имя в IMAP: алиасы, точное совпадение (без регистра)
    или последний сегмент вложенного пути (|, /, .)."""
    want = (audit_name or "").strip().strip("|/").strip()
    if not want:
        return None
    low = want.lower()
    if low in AUDIT_FOLDER_ALIASES:
        return AUDIT_FOLDER_ALIASES[low]
    for f in folders:
        dec = decode_mod_utf7(f).strip().lower()
        if dec == low or dec.split("|")[-1].split("/")[-1] == low:
            return f
    return None


def fetch_headers(conn, uids):
    """Пачечный FETCH заголовков MESSAGE-ID. Возвращает [(uid, message-id)]."""
    out = []
    # 500 вместо 100: на живом ящике 1831 письмо — 20 с против 80 с (замер 22.12.2026)
    for i in range(0, len(uids), 500):
        batch = uids[i:i + 500]
        typ, data = conn.uid("FETCH", b",".join(batch),
                             "(BODY.PEEK[HEADER.FIELDS (MESSAGE-ID)])")
        if typ != "OK":
            continue
        for item in data:
            if not (isinstance(item, tuple) and len(item) >= 2):
                continue
            mu = re.search(rb"UID (\d+)", item[0])
            if not mu:
                continue
            frag = email.message_from_bytes(item[1] or b"")
            mid = (frag.get("Message-ID") or "").strip().strip("<>").strip()
            out.append((mu.group(1), mid))
    return out


def search_uids_subject(conn, since, before, subject, tries=2):
    """UID SEARCH CHARSET UTF-8 SINCE <день> BEFORE <день+1> SUBJECT <литерал>.
    imaplib не умеет литералы внутри SEARCH — протокол ведём вручную
    (send/readline). Полнотекстовый бэкенд Яндекса флапает (NO [UNAVAILABLE]
    Backend error, замер 22.12.2026) — ретраим tries раз; BAD не ретраим.
    (uids | None, причина)."""
    payload = subject.encode("utf-8")
    for attempt in range(tries):
        tag = conn._new_tag().decode()
        try:
            conn.send(("%s UID SEARCH CHARSET UTF-8 SINCE %s BEFORE %s SUBJECT {%d}\r\n"
                       % (tag, since, before, len(payload))).encode())
            resp = conn.readline()
            final = resp
            if not resp.startswith(b"+"):
                # tagged-ответ мог прийти сразу (NO/BAD), без continuation
                if not resp.startswith(tag.encode()):
                    for _ in range(100):
                        ln = conn.readline()
                        final = ln
                        if ln.startswith(tag.encode()):
                            break
                if b"BAD" in final:
                    return None, final.decode("utf-8", "replace").strip()[:120]
                time.sleep(1)
                continue
            conn.send(payload + b"\r\n")
            uids, final = [], b""
            for _ in range(100):
                ln = conn.readline()
                if ln.startswith(b"* SEARCH"):
                    uids.extend(ln[8:].split())
                if ln.startswith(tag.encode()):
                    final = ln
                    break
            if final.startswith((tag + " OK").encode()):
                return uids, ""
            time.sleep(1)
        except SOCK_EXC:
            raise
        except Exception:
            time.sleep(1)
    return None, "SUBJECT-SEARCH не ответил после %d попыток" % tries


def search_uids(conn, criteria):
    """UID SEARCH по строке критериев. (uids | None, причина_отказа)."""
    try:
        typ, data = conn.uid("SEARCH", None, criteria)
    except SOCK_EXC:
        raise
    except Exception as e:
        return None, str(e)[:120]
    if typ != "OK":
        return None, "статус %s" % typ
    return (data[0] or b"").split(), ""


def imap_date_next(since_date):
    """'18-Dec-2026' -> '19-Dec-2026' (верхняя граница для BEFORE)."""
    m = re.match(r"(\d{1,2})-(\w{3})-(\d{4})$", (since_date or "").strip())
    if not m:
        return None
    mon = MONTHS.get(m.group(2).lower())
    if not mon:
        return None
    try:
        dt = datetime(int(m.group(3)), mon, int(m.group(1))) + timedelta(days=1)
    except ValueError:
        return None
    return "%02d-%s-%04d" % (dt.day, MONTHS_ABBR[dt.month - 1], dt.year)


def uidnext(conn, folder):
    """UIDNEXT папки через STATUS (быстрый запрос, не зависит от размера). None — не удался."""
    try:
        st, data = conn.status(folder, "(UIDNEXT)")
        if st == "OK" and data:
            raw = data[0] if isinstance(data[0], bytes) else str(data[0]).encode("ascii", "replace")
            m = re.search(rb"UIDNEXT (\d+)", raw)
            if m:
                return int(m.group(1))
    except SOCK_EXC:
        raise
    except Exception:
        pass
    return None


def tail_scan(conn, folder, msgid, since_date):
    """Резервный поиск для очень больших ящиков, где SEARCH SINCE обрывается
    сервером (socket EOF) или возвращает NO/пусто: идём от последнего UID вниз
    партиями по TAIL_BATCH, сверяем INTERNALDATE; письма нужного дня проверяем
    по Message-ID. UID в ящике растёт со временем, письмо сегодняшнего дня —
    в хвосте; день сравнивается в зоне сервера (INTERNALDATE) с since_date.
    Возвращает (uid | None, скан_дошёл_до_конца: bool)."""
    log("  SEARCH ненадёжен для этой папки — хвостовой скан по INTERNALDATE (день %s)" % since_date)
    top = uidnext(conn, folder)
    if not top:
        log("  ! STATUS UIDNEXT не сработал — хвостовой скан невозможен")
        return None, False
    hi = top - 1
    scanned = 0
    stale = 0
    while hi > 0:
        lo = max(1, hi - TAIL_BATCH + 1)
        uids = b",".join(str(u).encode() for u in range(lo, hi + 1))
        typ, data = conn.uid("FETCH", uids, "(INTERNALDATE)")
        if typ != "OK":
            log("  ! FETCH INTERNALDATE вернул %s — хвостовой скан прерван" % typ)
            return None, False
        in_day = []
        for item in data:
            if not isinstance(item, tuple) or len(item) < 2:
                continue
            mu = re.search(rb"UID (\d+)", item[0])
            mi = re.search(rb'INTERNALDATE "(\d{1,2}-\w{3}-\d{4})', item[0])
            if not mu or not mi:
                continue
            scanned += 1
            if mi.group(1).decode("ascii", "replace") == since_date:
                in_day.append(mu.group(1))
        if in_day:
            stale = 0
            for uid, mid in fetch_headers(conn, in_day):
                if mid == msgid:
                    return uid, True
        else:
            stale += 1
        if scanned and scanned % (TAIL_BATCH * 10) == 0:
            log("  скан хвоста: просмотрено %d писем" % scanned)
        if stale >= TAIL_STALE:
            break
        if scanned >= TAIL_MAX:
            log("  ! хвостовой скан остановлен: просмотрено %d писем (лимит)" % scanned)
            return None, False
        hi = lo - 1
    log("  хвостовой скан: просмотрено %d писем — письма с Message-ID нет" % scanned)
    return None, True


def find_in_folder(conn, folder, msgid, since_date, sender=None, subject=None):
    """Ищем письмо по Message-ID в папке. SEARCH HEADER у Яндекса по Message-ID
    не работает (проверено на живых ящиках), поэтому SEARCH + сверка заголовков.
    Скорость: три уровня сужения — SINCE+BEFORE+FROM "sender", затем
    SINCE+BEFORE+SUBJECT (полнотекстовый бэкенд флапает: две попытки, NO/пусто
    не доверяются), затем полный SINCE <день> + FETCH по пачкам.
    Возвращает (uid | None, имя_папки если папка реально проверена, иначе None,
    надёжно ли проверена папка: True — SEARCH или хвостовой скан дали ответ,
    False — SEARCH не ответил и скан не дал результата).
    ВАЖНО: после поиска папка ОСТАЁТСЯ выбранной — команда CLOSE здесь запрещена,
    она выталкивает (expunge) все письма с флагом \\Deleted в папке."""
    sel, err = select_folder(conn, folder)
    if sel is None:
        log("  ! SELECT папки %s не сработал: %s" % (decode_mod_utf7(folder), err))
        return None, None, False
    before = imap_date_next(since_date)
    if sender and before:
        try:
            narrow, _nerr = search_uids(conn, 'SINCE %s BEFORE %s FROM "%s"' % (since_date, before, sender))
        except SOCK_EXC:
            narrow = None
        if narrow:
            log("  SEARCH сужён (SINCE/BEFORE/FROM): %d кандидатов" % len(narrow))
            for uid, mid in fetch_headers(conn, narrow):
                if mid == msgid:
                    return uid, folder, True
        # пусто или msgid не среди суженных — не доверяем сужению
    if subject and before:
        subj_uids, _serr = search_uids_subject(conn, since_date, before, subject)
        if subj_uids:
            log("  SEARCH сужён (SINCE/BEFORE/SUBJECT): %d кандидатов" % len(subj_uids))
            for uid, mid in fetch_headers(conn, subj_uids):
                if mid == msgid:
                    return uid, folder, True
        # пусто/NO/BAD — не доверяем SUBJECT-сужению, идём на полный SINCE
    try:
        uids, err = search_uids(conn, "SINCE %s" % since_date)
    except SOCK_EXC as e:
        uids, err = None, "обрыв соединения: %s" % str(e)[:60]
    if uids:
        for uid, mid in fetch_headers(conn, uids):
            if mid == msgid:
                return uid, folder, True
    if uids is None:
        log("  ! SEARCH SINCE в папке %s вернул отказ: %s" % (decode_mod_utf7(folder), err or "без деталей"))
    else:
        # пусто: на очень больших ящиках сервер может тихо вернуть пустоту —
        # доверяем только если ящик небольшой
        top = uidnext(conn, sel)
        if top is not None and top - 1 <= TAIL_BIG_BOX:
            return None, folder, True
    tuid, tdone = tail_scan(conn, sel, msgid, since_date)
    if tuid:
        return tuid, folder, True
    return None, folder, bool(tdone)


def select_folder(conn, folder):
    errs = []
    for candidate in (folder, '"%s"' % folder):
        try:
            typ, _ = conn.select(candidate)
            if typ == "OK":
                return candidate, ""
            errs.append("%s" % typ)
        except SOCK_EXC:
            raise
        except Exception as e:
            errs.append(str(e)[:60])
    return None, "; ".join(errs)


MONTHS = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
          "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}
MONTHS_ABBR = ("Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")


def parse_internaldate(s):
    """INTERNALDATE IMAP ('21-Dec-2026 12:30:01 +0300') -> datetime UTC-aware."""
    m = re.match(r"(\d{1,2})-(\w{3})-(\d{4}) (\d{2}):(\d{2}):(\d{2}) ([+-])(\d{2})(\d{2})",
                 (s or "").strip().strip('"'))
    if not m:
        return None
    mon = MONTHS.get(m.group(2).lower())
    if not mon:
        return None
    try:
        dt = datetime(int(m.group(3)), mon, int(m.group(1)), int(m.group(4)),
                      int(m.group(5)), int(m.group(6)), tzinfo=timezone.utc)
        sign = 1 if m.group(7) == "+" else -1
        dt -= sign * timedelta(hours=int(m.group(8)), minutes=int(m.group(9)))
        return dt
    except ValueError:
        return None


def fetch_full(conn, uid):
    """(flags, internaldate, from, subject, date, message-id) письма.
    Вызывается в папке, выбранной find_in_folder (никаких CLOSE)."""
    typ, data = conn.uid("FETCH", uid,
                         "(FLAGS INTERNALDATE BODY.PEEK[HEADER.FIELDS "
                         "(MESSAGE-ID SUBJECT FROM DATE)])")
    if typ != "OK" or not data or not isinstance(data[0], tuple):
        return None
    meta, body = data[0]
    mu = re.search(rb"FLAGS \(([^)]*)\)", meta)
    flags = mu.group(1) if mu else b""
    mi = re.search(rb'INTERNALDATE "([^"]+)"', meta)
    idate = parse_internaldate(mi.group(1).decode("ascii", "replace")) if mi else None
    frag = email.message_from_bytes(body or b"")
    return (flags.decode("ascii", "replace"),
            idate,
            decode_hdr(frag.get("From", "")),
            decode_hdr(frag.get("Subject", "")),
            frag.get("Date", ""),
            (frag.get("Message-ID") or "").strip().strip("<>").strip())


def delete_in_folder(conn, folder, uid):
    """Адресное удаление: UID EXPUNGE удаляет ТОЛЬКО указанный uid (UIDPLUS).
    Общий EXPUNGE запрещён — он выталкивает все письма с флагом \\Deleted."""
    sel, err = select_folder(conn, folder)
    if sel is None:
        log("  ! SELECT папки %s не сработал: %s" % (decode_mod_utf7(folder), err))
        return False
    if "UIDPLUS" not in getattr(conn, "capabilities", ()):
        log("  ! сервер не поддерживает UIDPLUS — адресное удаление невозможно, ОТКАЗ "
            "(общий EXPUNGE запрещён: удалил бы все письма с \\Deleted в папке)")
        return False
    try:
        typ, _ = conn.uid("STORE", uid, "+FLAGS.SILENT", "(\\Deleted)")
        if typ != "OK":
            log("  ! STORE \\Deleted отклонён (uid=%s)" % uid)
            return False
        typ, data = conn.uid("EXPUNGE", uid)
        return typ == "OK"
    except SOCK_EXC:
        raise
    except Exception as e:
        log("  ! ошибка удаления (%s, uid=%s): %s" % (folder, uid, e))
        return False


def ask(prompt, auto_yes):
    if auto_yes:
        return True
    ans = input(prompt).strip().lower()
    return ans in ("y", "yes", "д", "да")


def show_summary(stats, interrupted=False):
    """Итоговый отчёт: в обычном завершении и при Ctrl+C (с пометкой «прервано»)."""
    print()
    print("РЕЗУЛЬТАТ ОБРАБОТКИ" + (" (прервано)" if interrupted else ""))
    print("Получателей:                    %2d" % stats["recipients"])
    if stats.get("skipped"):
        print("Пропущено (SKIP):              %2d" % stats["skipped"])
    print("Письмо найдено в ящиках:        %2d" % stats["found"])
    print("Удалено:                        %2d" % stats["deleted"])
    print("Отказ от удаления:              %2d" % stats["declined"])
    print("Не найдено:                     %2d" % stats["notfound"])
    print("Ошибки IMAP:                    %2d" % stats["imap_err"])
    print("Уже удалено окончательно:       %2d" % stats["purged"])
    print()
    print("Подробности: process_log.txt")
    log("ИТОГ%s: %s" % (" (прервано)" if interrupted else "", json.dumps(stats, ensure_ascii=False)))


# --------------------------------------------------------- статус по аудиту
# тип системной папки из folderType -> имя для IMAP (приоритет перед folderName)
FOLDER_TYPE_MAP = {
    "inbox": "INBOX", "trash": "Trash", "spam": "Spam",
    "sent": "Sent", "drafts": "Drafts", "outbox": "Sent",
}
LOCATION_TYPES = ("message_receive", "message_move", "message_trash",
                  "message_spam", "message_unspam", "message_purge", "message_copy")


def event_folder(e):
    """Папка события: приоритет у folderType (системная), иначе folderName."""
    ft = (e.get("folderType") or "").strip().lower()
    if ft in FOLDER_TYPE_MAP:
        return FOLDER_TYPE_MAP[ft]
    return (e.get("folderName") or "").strip()


def collect_mids(events, msgid):
    """mid'ы экземпляров нашего письма в ящике, включая копии (message_copy +
    destMid): приём даёт mid, копия создаёт новый экземпляр destMid."""
    mids = {e.get("mid") for e in events
            if (e.get("msgId") or "").strip("<>") == msgid and e.get("mid")}
    changed = True
    while changed:
        changed = False
        for e in events:
            if e.get("eventType") == "message_copy" and e.get("mid") in mids \
                    and e.get("destMid") and e.get("destMid") not in mids:
                mids.add(e.get("destMid"))
                changed = True
    return mids


def mailbox_status(events, msgid):
    """Сводка по ящику. Папка поиска — последнее известное местоположение письма:
    идём от последнего события назад; folderType имеет приоритет над folderName."""
    mids = collect_mids(events, msgid)

    def mine(e):
        if (e.get("msgId") or "").strip("<>") == msgid:
            return True
        return bool(e.get("mid")) and e.get("mid") in mids

    ev = sorted([e for e in events if mine(e)], key=lambda x: x.get("date") or "")
    if not ev:
        return None
    recv = next((e for e in ev if e.get("eventType") == "message_receive"), None)
    last = ev[-1]
    etype = last.get("eventType")
    # локационные события: последнее из purge/trash/spam/unspam/move/copy/receive
    loc = next((e for e in reversed(ev)
                if e.get("eventType") in LOCATION_TYPES), None)
    # состояние прочтения: последнее seen/unseen (если было)
    read = next((e for e in reversed(ev)
                 if e.get("eventType") in ("message_seen", "message_unseen")), None)
    loc_type = (loc.get("eventType") if loc else None)
    loc_folder = event_folder(loc) if loc else None

    def last_with_folder():
        for e in reversed(ev):
            f = event_folder(e)
            if f:
                return f
        return None

    if loc_type == "message_purge":
        status = "удалено окончательно"
        search_folder = None
    elif loc_type == "message_trash":
        # корзина важнее любой ранее известной папки письма
        status = "в корзине"
        search_folder = "Trash"
    elif loc_type == "message_spam":
        status = "в спаме"
        search_folder = "Spam"
    elif loc_type == "message_unspam":
        search_folder = loc_folder or last_with_folder()
        status = "возвращено из спама" + (" в «%s»" % search_folder if search_folder else "")
    elif loc_type == "message_move":
        search_folder = loc_folder or last_with_folder()
        status = "перемещено в «%s»" % (search_folder or "?")
    elif loc_type == "message_copy":
        search_folder = loc_folder or last_with_folder()
        status = "скопировано в «%s»" % (search_folder or "?")
    else:
        # только seen/unseen (или приём без папки): письмо там, где последнее
        # событие с информацией о папке (напр. seen в «All_SVO_IT» после приёма в Inbox)
        search_folder = last_with_folder()
        status = "не тронуто" + (" (в папке «%s»)" % search_folder if search_folder else "")
    ACTIONS = {"message_purge": "удалено окончательно", "message_trash": "в корзине",
               "message_spam": "в спаме", "message_unspam": "возвращено из спама",
               "message_move": "перемещено", "message_copy": "скопировано"}
    action = ACTIONS.get(loc_type, "на месте")
    read_state = read.get("eventType").replace("message_", "") if read else None
    if read:
        status += ", прочитано" if read.get("eventType") == "message_seen" else ", не прочитано"
    return {
        "recv": (msk_str(recv.get("date")), event_folder(recv) if recv else "") if recv else ("—", "—"),
        "last": (last.get("eventType"), msk_str(last.get("date"))),
        "status": status,
        "action": action,
        "read_state": read_state,
        "search_folder": search_folder,
        "purged": loc_type == "message_purge",
        "in_trash": loc_type == "message_trash",
    }


# ---------------------------------------------------------------- интерактив
def ask_missing(args):
    if not args.from_q:
        while True:
            v = input("Укажите Email отправителя: ").strip()
            if EMAIL_RE.match(v):
                args.from_q = v
                break
            print("  Похоже не email — повторите ввод (напр. user@domain.com)")
    for attr, prompt in (("start", "Время поиска От (ГГГГ-ММ-ДД ЧЧ:ММ): "),
                         ("end", "Время поиска До (ГГГГ-ММ-ДД ЧЧ:ММ): "),
                         ("subject", "Тема (или часть темы): ")):
        while not getattr(args, attr):
            v = input(prompt).strip()
            if v:
                setattr(args, attr, v)


def show_event(e, idx=None):
    p = ("[%d] " % idx) if idx is not None else ""
    print("%sДата      : %s (%s МСК)" % (p, e.get("date"), msk_str(e.get("date"))))
    print("%sMessage-ID: %s" % (p, e.get("msgId")))
    print("%sТема      : %s" % (p, e.get("subject") or "(пусто)"))
    print("%sОт кого   : %s" % (p, e.get("from")))
    recips = e.get("_recv_boxes")
    if recips:
        print("%sПолучатели: %s" % (p, ", ".join(recips)))
    else:
        print("%sПолучатели: %s" % (p, e.get("to") or "—"))
    if e.get("cc"):
        print("%sКопия(Cc) : %s" % (p, e.get("cc")))
    if e.get("bcc"):
        print("%sСкрытая(B): %s" % (p, e.get("bcc")))
    print("")


def pick_anchor(cands, auto_yes):
    if not cands:
        return None
    if len(cands) == 1:
        show_event(cands[0])
        if auto_yes or ask("Это то письмо? [Y/n]: ", False):
            return cands[0]
        return None
    print("Найдено %d кандидатов:" % len(cands))
    for i, e in enumerate(cands, 1):
        show_event(e, i)
    if auto_yes:
        log("--yes при нескольких кандидатах: отказ, уточните запрос")
        return None
    raw = input("Какое письмо обрабатывать? (номер, Enter — выйти): ").strip()
    try:
        j = int(raw)
        if 1 <= j <= len(cands):
            return cands[j - 1]
    except ValueError:
        pass
    return None


# --------------------------------------------------------------------- main
def main():
    global _LOG_PATH
    _LOG_PATH = os.path.join(script_dir(), "process_log.txt")

    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--from", dest="from_q", help="отправитель: email@domain.com")
    ap.add_argument("--start", help='время поиска От, МСК: "2026-12-18 15:22"')
    ap.add_argument("--end", help='время поиска До, МСК: "2026-12-18 15:24"')
    ap.add_argument("--subject", help="тема или её часть")
    ap.add_argument("--yes", action="store_true", help="удалять без подтверждения")
    args = ap.parse_args()

    env = load_env()
    audit_token = env.get("Y360_AUDIT_TOKEN", "")
    org = env.get("Y360_ORG") or ""
    if not org:
        print("Не указан ID организации Яндекс 360 — задайте Y360_ORG в .env (файл рядом со скриптом).")
        return 2
    app_id, app_secret = env.get("YANDEX_SERVICE_APP_ID", ""), env.get("YANDEX_SERVICE_APP_SECRET", "")
    skip_emails = {a.strip().lower() for a in (env.get(ENV_SKIP) or "").split(",") if a.strip()}

    log("=" * 74)
    log("y360_recall.py v%s — старт" % VERSION)
    if skip_emails:
        log("SKIP-ящики (%s), в обработку не входят: %s" % (ENV_SKIP, ", ".join(sorted(skip_emails))))

    ask_missing(args)
    desc = "Поиск письма от %s от %s до %s" % (args.from_q, args.start, args.end)
    if args.subject:
        desc += ", тема '%s'" % args.subject
    log(desc)
    try:
        t_start, t_end = parse_msk(args.start), parse_msk(args.end)
    except ValueError as e:
        log("! %s" % e)
        return 1
    if t_end <= t_start:
        log("! «Время поиска До» должно быть позже «Времени поиска От»")
        return 1
    if not audit_token:
        log("! нет Y360_AUDIT_TOKEN (.env) — аудит-лог недоступен, работаю без него")
        return 1
    if not app_id or not app_secret:
        log("! нет YANDEX_SERVICE_APP_ID/SECRET — IMAP-часть (шаг 4–5) выполнена не будет")
        log("  (после статистики работа завершится)")

    stats = {"recipients": 0, "purged": 0, "found": 0, "deleted": 0,
             "declined": 0, "notfound": 0, "imap_err": 0}

    try:
        # ---- этап 1: каталог
        log("Этап 1. Поиск отправителя")
        dmap = directory_map(org, audit_token)
        if dmap is None:
            log("! каталог недоступен — останавливаю работу (не могу отличить "
                "внутренних получателей от внешних)")
            return 1
        sender_email = args.from_q.strip().lower()
        sender_in_org = sender_email in dmap
        log("Отправитель %s %s" % (sender_email,
                                   "в каталоге организации" if sender_in_org else "НЕ в каталоге (внешний)"))

        # ---- этап 2: якорное событие
        anchor_type = "mailbox_send" if sender_in_org else "message_receive"
        log("Этап 2. Поиск якорного события (%s) за %s — %s МСК..."
            % (anchor_type, msk_str(iso_utc(t_start)), msk_str(iso_utc(t_end))))
        q = ("?pageSize=100&types=%s&afterDate=%s&beforeDate=%s"
             % (anchor_type, urllib.parse.quote(iso_utc(t_start)), urllib.parse.quote(iso_utc(t_end))))
        events = audit_fetch(org, audit_token, q)
        log("Аудит: %d событий" % len(events))
        cands = [e for e in events
                 if args.from_q.lower() in (e.get("from") or "").lower()
                 and args.subject.lower() in (e.get("subject") or "").lower()]
        cands.sort(key=lambda x: x.get("date") or "")
        if not cands:
            log("Совпадений в аудит-логе за период нет — выхожу.")
            return 0
        # приёмы одного письма дают несколько событий с одинаковым Message-ID
        # (по одному на ящик) — дедуп по msgId, чтобы не выбирать одно и то же;
        # ящики приёма группы показываются в карточке в поле «Получатели»
        groups = {}
        for e in cands:
            key = (e.get("msgId") or "").strip("<>")
            if not key:
                key = "uniq:" + (e.get("uniqId") or str(id(e)))
            groups.setdefault(key, []).append(e)
        cands = [grp[0] for grp in groups.values()]
        for grp in groups.values():
            if len(grp) > 1:
                boxes = []
                for e in grp:
                    em = (e.get("userLogin") or "").lower()
                    if em and em not in boxes and em not in skip_emails:
                        boxes.append(em)
                grp[0]["_recv_boxes"] = boxes
        anchor = pick_anchor(cands, args.yes)
        if not anchor:
            log("Письмо не выбрано — выхожу.")
            return 0
        msgid = (anchor.get("msgId") or "").strip("<>")
        anchor_dt = parse_iso(anchor["date"])

        # ---- этап 3: получатели
        log("Этап 3. Сбор получателей...")
        after3 = iso_utc(anchor_dt - timedelta(minutes=3))
        before_now = iso_utc(datetime.now(timezone.utc))
        after3_q = urllib.parse.quote(after3)
        if sender_in_org:
            # все отправки этого письма в окне ±3 мин (To/Cc/Bcc)
            q = ("?pageSize=100&types=mailbox_send&afterDate=%s&beforeDate=%s"
                 % (after3_q, urllib.parse.quote(iso_utc(anchor_dt + timedelta(minutes=3)))))
            send_events = audit_fetch(org, audit_token, q)
            sends = [e for e in send_events
                     if (e.get("msgId") or "").strip("<>") == msgid
                     and args.from_q.lower() in (e.get("from") or "").lower()
                     and args.subject.lower() in (e.get("subject") or "").lower()]
            recv, external, skipped_here = [], [], []
            for e in sends:
                for field in ("to", "cc", "bcc"):
                    for m in EMAIL_RE.findall(e.get(field) or ""):
                        addr = m.lower()
                        if addr == sender_email or addr in recv or addr in external:
                            continue
                        if addr in skip_emails and addr in dmap:
                            skipped_here.append(addr)
                            continue
                        (recv if addr in dmap else external).append(addr)
            if skipped_here:
                log("Пропущены ящики из SKIP-списка: %s" % ", ".join(skipped_here))
            stats["skipped"] = len(skipped_here)
            log("Отправок письма в окне ±3 мин: %d; внутренних получателей: %d; внешних: %d"
                % (len(sends), len(recv), len(external)))
            if external:
                log("Внешняя отправка (не в каталоге, пропускаю): %s" % ", ".join(external))
            if not recv:
                log("Внутренних получателей нет — выхожу.")
                return 0
            uids = [str(dmap[a]) for a in recv]
            q_base = "?pageSize=100&%s" % "&".join("includeUids=" + u for u in uids)
        else:
            # приёмы письма по msgId в окне ±3 мин (по всему аудит-логу)
            q = ("?pageSize=100&types=message_receive&afterDate=%s&beforeDate=%s"
                 % (after3_q, urllib.parse.quote(iso_utc(anchor_dt + timedelta(minutes=3)))))
            recv_events = audit_fetch(org, audit_token, q)
            recvs = [e for e in recv_events if (e.get("msgId") or "").strip("<>") == msgid]
            recv, uids, skipped_recv = [], [], []
            for e in recvs:
                em = (e.get("userLogin") or "").lower()
                uid = str(e.get("userUid") or "")
                if EMAIL_RE.match(em) and uid and em not in recv:
                    if em in skip_emails:
                        skipped_recv.append(em)
                        continue
                    recv.append(em)
                    uids.append(uid)
            if skipped_recv:
                log("Пропущены ящики из SKIP-списка: %s" % ", ".join(skipped_recv))
            stats["skipped"] = len(skipped_recv)
            log("Приёмов письма в окне ±3 мин: %d; ящиков: %s" % (len(recvs), len(recv)))
            if not recv:
                log("Получателей письма в аудите не найдено — выхожу.")
                return 0
            q_base = ("?pageSize=100&%s"
                      % "&".join("includeUids=" + u for u in uids))

        # ---- этап 4: события по ящикам, последнее событие = статус
        log("Этап 4. Получаю статусы по ящикам от %s до %s"
            % (msk_str(after3)[:16], msk_str(before_now)[:16]))
        t4 = time.time()
        all_events = audit_fetch_windowed(org, audit_token, q_base, after3, before_now)
        log("Этап 4: %d событий, %.1f сек" % (len(all_events), time.time() - t4))
        by_box = {}
        for e in all_events:
            em = (e.get("userLogin") or "").lower()
            if EMAIL_RE.match(em):
                by_box.setdefault(em, []).append(e)

        rows = []   # (email, mailbox_status | None)
        stats.setdefault("skipped", 0)
        for em in sorted(set(recv) | set(by_box)):
            if em in skip_emails:
                stats["skipped"] += 1
                continue
            st = mailbox_status(by_box.get(em, []), msgid)
            rows.append((em, st))

        # ---- СТАТИСТИКА таблицей (выравнивание по самой длинной строке)
        stat_rows = []
        for em, st in rows:
            if not st:
                stat_rows.append((em, "приёма нет в аудите", "—", "—"))
            else:
                read_s = {"seen": "прочитано", "unseen": "не прочитано"}.get(st.get("read_state"), "—")
                stat_rows.append((em, st["action"], st["search_folder"] or "—", read_s))
        w0 = max(len("Email"), max(len(r[0]) for r in stat_rows))
        w1 = max(len("Статус"), max(len(r[1]) for r in stat_rows))
        w2 = max(len("Папка"), max(len(r[2]) for r in stat_rows))
        w3 = max(len("Прочитано"), max(len(r[3]) for r in stat_rows))
        line = "-" * (w0 + w1 + w2 + w3 + 9)
        print("СТАТИСТИКА")
        print(line)
        print("%-*s | %-*s | %-*s | %-*s" % (w0, "Email", w1, "Статус", w2, "Папка", w3, "Прочитано"))
        print(line)
        for r in stat_rows:
            print("%-*s | %-*s | %-*s | %-*s" % (w0, r[0], w1, r[1], w2, r[2], w3, r[3]))
        print(line)
        print("")

        # ---- этап 5–6: IMAP
        if not app_id or not app_secret:
            log("IMAP-часть пропущена (нет сервисного приложения). Работа завершена.")
            return 0
        imap_date = anchor_dt.astimezone(MSK).strftime("%d-%b-%Y")

        stats["recipients"] = len(rows)

        log("Этап 5. Поиск писем в ящиках получателей")
        for em, st in rows:
            if st and st["purged"]:
                log("%s: удалено окончательно по аудиту — IMAP не трогаю." % em)
                stats["purged"] += 1
                continue
            target = st["search_folder"] if st else None
            if st:
                log("%s: %s, поиск в IMAP (папка по аудиту: %s)."
                    % (em, st["action"], target or "не определена"))
            else:
                log("%s: событий письма в аудите нет, поиск в IMAP." % em)
            try:
                tok = service_token(app_id, app_secret, em)
                box = {"user": em, "token": tok, "conn": imap_connect(em, tok)}
            except Exception as e:
                log("  ! вход в ящик не удался: %s" % e)
                stats["imap_err"] += 1
                continue
            try:
                folders = imap_retry(box, list_folders)
                if not folders:
                    log("  ! список папок пуст")
                    stats["imap_err"] += 1
                    continue
                uid = None
                checked = None
                if target:
                    tname = match_audit_folder(target, folders)
                    if tname:
                        try:
                            uid, checked, verified = imap_retry(box, find_in_folder, tname, msgid, imap_date, args.from_q, args.subject)
                        except Exception as e:
                            log("  ! папка %s недоступна после %d попыток: %s"
                                % (decode_mod_utf7(tname), RECONN_TRIES, str(e)[:80]))
                            uid, checked, verified = None, None, False
                        if uid:
                            log("  Найдено в последней папке аудита «%s» (IMAP: %s)" % (target, decode_mod_utf7(tname)))
                        elif verified:
                            log("  В папке из аудита «%s» письма нет — НЕВЕРНАЯ РАБОТА аудита." % target)
                        else:
                            log("  Папку «%s» надёжно проверить не удалось (SEARCH не ответил, скан не дал результата)." % target)
                    else:
                        log("  Папка «%s» в ящике не найдена (список: %s)" % (target, ", ".join(decode_mod_utf7(f) for f in folders)))
                if uid is None:
                    # перебор остальных папок, исключая уже проверенную (SELECT переключает
                    # папку сам — CLOSE запрещён: он выталкивает все \Deleted)
                    log("  Перебор остальных папок (исключая %s)..." % decode_mod_utf7(checked or target or "—"))
                    for f in folders:
                        if checked and f == checked:
                            continue
                        try:
                            uid2, folder, _v = imap_retry(box, find_in_folder, f, msgid, imap_date, args.from_q, args.subject)
                        except Exception as e:
                            log("  ! папка %s недоступна после %d попыток: %s"
                                % (decode_mod_utf7(f), RECONN_TRIES, str(e)[:80]))
                            continue
                        if uid2:
                            uid, checked = uid2, folder
                            log("  Найдено в ДРУГОЙ папке: «%s»" % decode_mod_utf7(f))
                            break
                if uid is None:
                    log("  Итог: письмо в ящике %s не найдено ни в одной папке." % em)
                    stats["notfound"] += 1
                    continue
                # повторная проверка: Message-ID и дата письма против аудита
                info = imap_retry(box, fetch_full, uid)
                if not info:
                    log("  ! не удалось прочитать письмо (uid=%s) — не удаляю." % uid.decode())
                    stats["imap_err"] += 1
                    continue
                if (info[5] or "").strip("<>") != msgid:
                    log("  ! Message-ID письма в ящике (%s) не совпал с аудитом (%s) — "
                        "удаление ЗАПРЕЩЕНО." % (info[5], msgid))
                    stats["imap_err"] += 1
                    continue
                idate = info[1]
                date_ok = idate is not None and abs((idate - anchor_dt).total_seconds()) <= 3600
                if not date_ok:
                    idate_s = idate.astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S") if idate else "—"
                    log("  ! INTERNALDATE письма (%s МСК) расходится с аудитом (%s) больше чем "
                        "на час — удаление возможно только с явным подтверждением оператора."
                        % (idate_s, msk_str(anchor["date"])))
                    if args.yes:
                        log("  --yes не обходит проверку даты — ящик %s пропущен." % em)
                        stats["imap_err"] += 1
                        continue
                    if not ask("  Всё равно удалить? [y/N]: ", False):
                        log("  Пропущено по решению оператора (расхождение даты): %s" % em)
                        stats["declined"] += 1
                        continue
                seen = "\\Seen" in (info[0] or "")
                print("-" * 74)
                print("Ящик   : %s" % em)
                print("Папка  : %s" % decode_mod_utf7(checked))
                print("От кого: %s" % info[2])
                print("Тема   : %s" % info[3])
                print("Дата   : %s" % info[4])
                print("Статус : %s" % ("Прочитано" if seen else "Не прочитано"))
                print("-" * 74)
                stats["found"] += 1
                log("Найдено: %s, папка %s, uid %s, INTERNALDATE %s, тема %r"
                    % (em, decode_mod_utf7(checked), uid.decode(),
                       idate.astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S") if idate else "—", info[3]))
                if ask("Удалить письмо из папки '%s' (uid=%s)? [y/N]: " % (decode_mod_utf7(checked), uid.decode()), args.yes):
                    if imap_retry(box, delete_in_folder, checked, uid):
                        log("УДАЛЕНО (UID EXPUNGE): %s, папка %s (uid=%s)"
                            % (em, decode_mod_utf7(checked), uid.decode()))
                        stats["deleted"] += 1
                    else:
                        log("! НЕ УДАЛОСЬ удалить: %s, папка %s (uid=%s)"
                            % (em, decode_mod_utf7(checked), uid.decode()))
                        stats["imap_err"] += 1
                else:
                    log("Пропущено по решению оператора: %s (uid=%s)" % (em, uid.decode()))
                    stats["declined"] += 1
            finally:
                try:
                    if box.get("conn"):
                        box["conn"].logout()
                except Exception:
                    pass

        # ---- этап 6: итоговый отчёт
        show_summary(stats)
        log("=" * 74)
        log("Готово.")
        return 0
    except KeyboardInterrupt:
        log("Прервано пользователем.")
        show_summary(stats, interrupted=True)
        log("=" * 74)
        return 130
    except Exception as e:
        import traceback
        log("! ФАТАЛЬНО: %s" % e)
        log(traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())
