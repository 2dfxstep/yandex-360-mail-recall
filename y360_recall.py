#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""y360_recall v2.5.2 — поиск и адресное удаление письма в ящиках Яндекс 360.

Архитектура IMAP-first: короткий аудит (окно ±3 мин от якорного события) даёт
получателей и начальные папки; письмо ищется в IMAP каждого внутреннего
получателя (readonly: SEARCH по дате/теме -> точная сверка Message-ID) и
удаляется адресно (STORE \\Deleted + UID EXPUNGE). Общий EXPUNGE и CLOSE
запрещены. Расширенный аудит-лог запрашивается только для проблемных ящиков
(не найдено / IMAP недоступен / не все экземпляры обнаружены).

Использование (PowerShell):
  python y360_recall.py --from addr@example.net --start "2026-12-18 15:22" `
      --end "2026-12-18 15:24" --subject "часть темы" [--yes] [--dry-run]
  python y360_recall.py --probe-filters   # проверка серверных фильтров аудита
  без параметров — интерактивный ввод.

.env (рядом со скриптом или в текущем каталоге):
  Y360_AUDIT_TOKEN=...              # токен чтения аудита почты
  Y360_DIRECTORY_TOKEN=...          # необязательно: отдельный токен каталога
  YANDEX_SERVICE_APP_ID=...         # сервисное приложение (token-exchange)
  YANDEX_SERVICE_APP_SECRET=...
  Y360_ORG=12345678  # пример; укажите ID своей организации
  Y360_RECALL_SKIP_EMAILS=ceo@...,boss@...   # ящики, которые не трогать
  IMAP_HOST / IMAP_PORT             # необязательные переопределения
"""
import argparse
import base64
import email
import email.header
import email.policy
import email.utils
import imaplib
import json
import os
import re
import ssl
import socket
import threading
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone

VERSION = "2.5.2"
SOCKET_TIMEOUT = 30     # сек: таймаут сокета (ТЗ); SELECT/SEARCH быстрее — testimap проверит
FETCH_BATCH = 150       # писем в партии FETCH (ТЗ: 100–200)
SCAN_MAX = 3000       # максимальный охват резервного FETCH-скана на папку
BOX_BUDGET = 120        # сек: бюджет обработки одного ящика
API_MIN_INTERVAL = 0.15 # сек между запросами к API 360 (общий rate limit)
AUDIT_PAGE_SIZE = 100   # максимум спецификации Audit API
AUDIT_MAX_PAGES = 300   # предохранитель пагинации: дальше — неполная выборка

ENV_SKIP = "Y360_RECALL_SKIP_EMAILS"
AUDIT_API = "https://api360.yandex.net/security/v1/org/{org}/audit_log/mail"
DIR_API_NEW = ("https://cloud-api.yandex.net/v1/directory/organizations/{org}/users"
               "?limit=1000&offset={offset}")
DIR_API_OLD = ("https://api360.yandex.net/directory/v1/org/{org}/users"
               "?perPage=1000&page={page}")
TOKEN_URL = "https://oauth.yandex.ru/token"
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
MSK = timezone(timedelta(hours=3))
ENV_KEYS = ("Y360_AUDIT_TOKEN", "Y360_DIRECTORY_TOKEN", "YANDEX_SERVICE_APP_ID",
            "YANDEX_SERVICE_APP_SECRET", "Y360_ORG")

TOKEN_CACHE = {}          # email -> (token, время, expires_in)
TOKEN_TTL_MIN = 55
_LOG_PATH = [None]
API_CALLS = [0]           # запросы к API 360 (аудит/каталог), для лога и итогов
_LAST_API = [0.0]

# типы событий для окна ±3 мин и расширенного аудита; mailbox_send/forward/answer
# и seen/unseen не нужны в обычном поиске: прочтение читаем из FLAGS.
STAGE4_TYPES = ("message_receive", "message_move", "message_copy",
                "message_trash", "message_purge", "message_spam", "message_unspam")
EXTENDED_TYPES = STAGE4_TYPES + ("message_seen", "message_unseen")
# локационные события: последнее по экземпляру = текущее местоположение;
# message_copy создаёт НОВЫЙ экземпляр (destMid) и не меняет местоположение исходного
LOCATION_TYPES = ("message_receive", "message_move", "message_trash",
                  "message_spam", "message_unspam", "message_purge")
# folderType -> имя для IMAP (приоритет перед folderName); прочие (archive,
# restored, ...) берём из folderName и сверяем с IMAP LIST
FOLDER_TYPE_MAP = {
    "inbox": "INBOX", "trash": "Trash", "spam": "Spam",
    "sent": "Sent", "drafts": "Drafts", "outbox": "Sent",
    "archive": "Archive",
}
AUDIT_FOLDER_ALIASES = {
    "входящие": "INBOX", "inbox": "INBOX",
    "корзина": "Trash", "trash": "Trash",
    "спам": "Spam", "spam": "Spam",
    "архив": "Archive", "archive": "Archive",
    "отправленные": "Sent", "sent": "Sent",
    "черновики": "Drafts", "drafts": "Drafts",
}

# итоговые статусы ящиков (ТЗ 11)
R_FOUND = "Найдено"
R_FOUND_DRY = "Найдено, без удаления"
R_DELETED = "Удалено скриптом"
R_PURGED = "Удалено ранее по аудиту"
R_DECLINED = "Удаление отклонено"
R_NOT_FOUND = "Не найдено в проверенном диапазоне"
R_INCOMPLETE = "Поиск выполнен не полностью"
R_IMAP_ERR = "Ошибка доступа к почте"
R_DEL_ERR = "Ошибка удаления"
R_DEL_UNKNOWN = "Неопределённый результат удаления"
R_SKIPPED = "Пропущено по настройкам"
R_EXTERNAL = "Внешний получатель"
# слияние статусов экземпляров в статус ящика: худший приоритетнее
PRIORITY = (R_DEL_UNKNOWN, R_DEL_ERR, R_IMAP_ERR, R_INCOMPLETE, R_NOT_FOUND, R_DECLINED,
            R_DELETED, R_FOUND_DRY, R_FOUND, R_PURGED,
            R_SKIPPED, R_EXTERNAL)


def script_dir():
    return os.path.dirname(os.path.abspath(sys.argv[0])) or os.getcwd()


def log(msg, pr=True):
    line = "[%s] %s" % (datetime.now(MSK).strftime("%Y-%m-%d %H:%M:%S"), msg)
    if pr:
        print(line, flush=True)
    try:
        if not _LOG_PATH[0]:
            _LOG_PATH[0] = os.path.join(script_dir(), "process_log.txt")
        with open(_LOG_PATH[0], "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def table(headers, rows):
    """Таблица с выравниванием, без повторяющихся временных меток в консоли."""
    def clean(value):
        return " ".join(str(value).split())
    headers = [clean(h) for h in headers]
    rows = [[clean(v) for v in row] for row in rows]
    widths = [max([len(h)] + [len(row[i]) for row in rows])
              for i, h in enumerate(headers)]
    rule = "+" + "+".join("-" * (w + 2) for w in widths) + "+"
    def format_row(row):
        return "| " + " | ".join(v.ljust(w) for v, w in zip(row, widths)) + " |"
    for line in [rule, format_row(headers), rule, *map(format_row, rows), rule]:
        print(line, flush=True)
        log(line, pr=False)


def load_env():
    """Окружение: переменные процесса + .env (script_dir, затем cwd). Значения
    из .env не перекрывают уже заданные переменные окружения."""
    env = dict(os.environ)
    for base in (script_dir(), os.getcwd()):
        p = os.path.join(base, ".env")
        if not os.path.isfile(p):
            continue
        try:
            with open(p, encoding="utf-8", errors="replace") as f:
                for line in f:
                    line = line.strip()
                    if not line or line.startswith("#") or "=" not in line:
                        continue
                    k, v = line.split("=", 1)
                    k, v = k.strip(), v.strip().strip('"').strip("'")
                    if k and k not in env:
                        env[k] = v
        except OSError:
            pass
    if not env.get("YANDEX_SERVICE_APP_SECRET") and env.get("SECRET"):
        env["YANDEX_SERVICE_APP_SECRET"] = env["SECRET"]
    return env


def parse_msk(s):
    """'2026-12-18 15:22' -> datetime (МСК). Дата без времени = 00:00."""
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
    """ISO-дата аудита (миллисекунды и смещение сохраняются) -> datetime UTC-aware."""
    raw = (s or "").strip()
    m = re.match(r"(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})(?:\.(\d+))?(Z|[+-]\d{2}:?\d{2})?$", raw)
    if not m:
        raise ValueError("не понял ISO-дату: %r" % raw)
    dt = datetime.strptime(m.group(1), "%Y-%m-%dT%H:%M:%S").replace(tzinfo=timezone.utc)
    if m.group(2):
        dt = dt.replace(microsecond=int((m.group(2) + "000")[:6]))
    off = m.group(3)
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


def norm_mid(s):
    """Единое представление Message-ID: только внешние пробелы и угловые скобки.
    Регистр не изменяется, поиск по подстроке запрещён."""
    return (s or "").strip().strip("<>").strip()


def norm_uid(v):
    """UID пользователя к единой строке цифр. Directory API может вернуть id как
    integer, Audit Log API — userUid как string<uint64>; всё приводим к строке
    без ведущих нулей (ошибка v2.4 «6 приёмов — 0 ящиков» больше невозможна).
    None — некорректное значение."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return str(v) if v > 0 else None
    s = str(v).strip()
    if not s.isdigit():
        return None
    n = int(s)
    return str(n) if n > 0 else None


# ------------------------------------------------------------------- HTTP
def _rate_limit():
    pause = API_MIN_INTERVAL - (time.time() - _LAST_API[0])
    if pause > 0:
        time.sleep(pause)


def http_get_json(url, token, retries=2, timeout=35):
    """GET JSON: 429 — ждём Retry-After (до 60 с); 5xx/сеть — одна повторная
    попытка; прочие коды возвращаем сразу. (статус, dict); 599 — сеть."""
    for attempt in range(max(1, retries)):
        try:
            _rate_limit()
            API_CALLS[0] += 1
            _LAST_API[0] = time.time()
            req = urllib.request.Request(url, headers={"Authorization": "OAuth " + token})
            with urllib.request.urlopen(req, context=ssl.create_default_context(),
                                        timeout=timeout) as resp:
                return resp.status, json.load(resp)
        except urllib.error.HTTPError as e:
            e.read()
            if e.code == 429:
                ra = e.headers.get("Retry-After") if e.headers else None
                try:
                    wait = int(ra)
                except (TypeError, ValueError):
                    wait = 15
                wait = max(0, min(wait, 60))
                log("  HTTP 429 — пауза %d с (Retry-After)" % wait)
                time.sleep(wait)
                continue
            if e.code >= 500 and attempt + 1 < retries:
                time.sleep(2)
                continue
            return e.code, {}
        except Exception:
            if attempt + 1 < retries:
                time.sleep(1.5)
    return 599, {}


def http_post(url, data):
    req = urllib.request.Request(url, data=data,
                                 headers={"Content-Type": "application/x-www-form-urlencoded"})
    with urllib.request.urlopen(req, context=ssl.create_default_context(), timeout=35) as resp:
        return json.load(resp)


# ------------------------------------------------------- аудит-лог (API 360)
def audit_query(org, token, params, client_uids=None, client_types=None):
    """GET audit_log/mail с пагинацией до конца. params: afterDate/beforeDate
    (ISO), types/includeUids (кортежи). Фильтрация — по мере получения страниц:
    если сервер проигнорировал фильтры, лишнее отбрасывается на клиенте
    (client_uids — множество строковых UID, client_types — множество типов).
    Дубли снимаются по uniqId. Повтор pageToken или ошибка страницы = НЕПОЛНАЯ
    выборка -> RuntimeError. События за пределами фильтров не хранятся."""
    q = ["pageSize=%d" % AUDIT_PAGE_SIZE]
    q += ["types=" + urllib.parse.quote(t) for t in params.get("types", ())]
    q += ["includeUids=" + urllib.parse.quote(u) for u in params.get("includeUids", ())]
    for k in ("afterDate", "beforeDate"):
        if params.get(k):
            q.append("%s=%s" % (k, urllib.parse.quote(params[k])))
    tok, pages, seen_toks, ev, uniq = None, 0, set(), [], set()
    while True:
        pages += 1
        if tok:
            if tok in seen_toks:
                raise RuntimeError("аудит: сервер повторяет pageToken — выборка неполная (страниц %d)" % pages)
            seen_toks.add(tok)
        url = (AUDIT_API.format(org=org) + "?" + "&".join(q)
               + (("&pageToken=" + urllib.parse.quote(tok)) if tok else ""))
        st, d = 599, {}
        for attempt in range(2):
            if attempt:
                time.sleep(2)
            st, d = http_get_json(url, token)
            if st != 599:
                break
        if st != 200:
            raise RuntimeError("audit API HTTP %s (страница %d)" % (st, pages))
        page_ev = d.get("events")
        if not isinstance(page_ev, list):
            raise RuntimeError("audit API: неожиданная структура ответа (страница %d)" % pages)
        for e in page_ev:
            if client_uids is not None and norm_uid(e.get("userUid")) not in client_uids:
                continue
            if client_types and e.get("eventType") not in client_types:
                continue
            key = e.get("uniqId") or (e.get("eventType"), e.get("userLogin"), e.get("date"), e.get("mid"))
            if key in uniq:
                continue
            uniq.add(key)
            ev.append(e)
        tok = d.get("nextPageToken")
        if not tok:
            return ev
        if pages >= AUDIT_MAX_PAGES:
            raise RuntimeError("аудит: выборка оборвана на %d страницах" % pages)
        time.sleep(0.05)


def probe_filters(org, token):
    """Живая проверка серверных фильтров includeUids и types (ТЗ 8): одинаковый
    короткий интервал, один запрос без фильтров, один с includeUids, один с
    types; сравнение и распределение по userUid и типам. Только чтение."""
    now = datetime.now(timezone.utc)
    base = {"afterDate": iso_utc(now - timedelta(minutes=2)), "beforeDate": iso_utc(now)}
    ev1 = audit_query(org, token, base)
    log("Без фильтров: %d событий" % len(ev1))
    if not ev1:
        log("  событий нет — увеличьте окно в probe_filters или проверьте права токена")
        return
    cnt_t, cnt_u = {}, {}
    for e in ev1:
        cnt_t[e.get("eventType")] = cnt_t.get(e.get("eventType"), 0) + 1
        u = norm_uid(e.get("userUid")) or "—"
        cnt_u[u] = cnt_u.get(u, 0) + 1
    log("  по типам: %s" % ", ".join("%s=%d" % kv for kv in sorted(cnt_t.items(), key=lambda x: -x[1])))
    top = sorted(cnt_u.items(), key=lambda x: -x[1])[:10]
    log("  по userUid: %d уникальных; top10: %s"
        % (len(cnt_u), ", ".join("%s=%d" % kv for kv in top)))
    uid0 = next((uid for uid, _ in top if uid != "—"), None)
    if uid0 is None:
        log("Нет корректных userUid для проверки фильтра")
        return
    ev2 = audit_query(org, token, dict(base, includeUids=(uid0,)))
    others = {norm_uid(e.get("userUid")) for e in ev2} - {uid0}
    log("С includeUids=%s: %d событий (ожидалось <=%d); посторонних userUid: %d"
        % (uid0, len(ev2), cnt_u[uid0], len(others)))
    ok_u = (not others) and len(ev2) <= cnt_u[uid0]
    ev3 = audit_query(org, token, dict(base, types=("message_receive", "message_purge")))
    bad_t = {e.get("eventType") for e in ev3} - {"message_receive", "message_purge"}
    log("С types=message_receive+message_purge: %d событий; посторонних типов: %s"
        % (len(ev3), ", ".join(sorted(bad_t)) or "нет"))
    if ok_u and not bad_t:
        log("ВЫВОД: серверные фильтры работают — расширенный аудит может полагаться на них.")
    else:
        log("ВЫВОД: фильтры ненадёжны — клиентская фильтрация ОБЯЗАТЕЛЬНА (в v2.5 включена всегда).")


# --------------------------------------------------------------- каталог
def _dir_item_to_users(u, got, canon):
    """Пользователь каталога -> email/алиасы -> uid (строка) + канонический адрес.
    False — запись непригодна (нет числового uid или ни одного корректного email)."""
    uid = norm_uid(u.get("id"))
    if uid is None:
        return False
    ems = []
    for k in ("email", "default_email"):
        v = (u.get(k) or "").strip().lower()
        if EMAIL_RE.match(v) and v not in ems:
            ems.append(v)
    for c in u.get("contacts") or []:
        if isinstance(c, dict) and c.get("type") == "email" and c.get("alias"):
            v = str(c.get("value") or "").strip().lower()
            if EMAIL_RE.fullmatch(v) and v not in ems:
                ems.append(v)
    domains = {v.rsplit("@", 1)[1] for v in ems}
    for a in (u.get("aliases") or []):
        v = (a if isinstance(a, str) else ((a.get("email") if isinstance(a, dict) else "") or "")).strip().lower()
        if EMAIL_RE.fullmatch(v) and v not in ems:
            ems.append(v)
        elif re.fullmatch(r"[a-z0-9._%+\-]+", v) and len(domains) == 1:
            v = v + "@" + next(iter(domains))
            if v not in ems:
                ems.append(v)
    if not ems:
        return False
    canon.setdefault(uid, ems[0])
    for em in ems:
        if em in got and got[em] != uid:
            return False
        got[em] = uid
    return True


def directory_map_new(org, token):
    """Актуальный (документированный) Directory API: items + total.
    Возвращает (email->uid, uid->канонический email) или None (ошибка/неполная
    пагинация/плохая структура)."""
    got, canon, offset, seen_ids = {}, {}, 0, set()
    while True:
        st, d = http_get_json(DIR_API_NEW.format(org=org, offset=offset), token)
        if st != 200:
            return None
        items = d.get("items")
        if not isinstance(items, list):
            return None
        total = d.get("total")
        if not isinstance(total, int) or total < 0:
            return None
        if not items:
            if offset < total:
                return None
            break
        for u in items:
            if not isinstance(u, dict) or not _dir_item_to_users(u, got, canon):
                return None
            uid = norm_uid(u.get("id"))
            if uid in seen_ids:
                return None
            seen_ids.add(uid)
        offset += len(items)
        if offset >= total:
            break
        if offset > 20000:
            return None
    return (got, canon) if got else None


def directory_map_old(org, token, max_pages=10):
    """Старый endpoint (fallback): users + пагинация page. Fail-closed."""
    got, canon, page, seen_ids = {}, {}, 1, set()
    while page <= max_pages:
        st, d = http_get_json(DIR_API_OLD.format(org=org, page=page), token)
        if st != 200:
            log("! каталог (старый endpoint) недоступен (HTTP %s)" % st)
            return None
        users = d.get("users")
        if not isinstance(users, list) or not users:
            return None
        for u in users:
            if not isinstance(u, dict) or not _dir_item_to_users(u, got, canon):
                return None
            uid = norm_uid(u.get("id"))
            if uid in seen_ids:
                return None
            seen_ids.add(uid)
        if len(users) < 1000:
            return (got, canon) or None
        page += 1
    log("! каталог: достигнут лимит страниц (%d) — выборка неполная" % max_pages)
    return None


def directory_map(org, token):
    """(email -> uid-строка, uid -> канонический email). Основной — актуальный
    endpoint, старый — fallback."""
    got = directory_map_new(org, token)
    if got is not None:
        return got
    log("Пробую fallback: старый directory endpoint...")
    return directory_map_old(org, token)


# ------------------------------------------------------------ token-exchange
def service_token(app_id, app_secret, user_email, retries=2):
    """Токен ящика user_email через сервисное приложение (token-exchange), с кешем."""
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
    for attempt in range(max(1, retries)):
        try:
            d = http_post(TOKEN_URL, data)
            tok = d.get("access_token")
            if not tok:
                raise RuntimeError("в ответе нет access_token")
            TOKEN_CACHE[key] = (tok, time.time(), int(d.get("expires_in") or 3600))
            return tok
        except urllib.error.HTTPError as e:
            body = e.read().decode("utf-8", "replace")[:200]
            if e.code in (429, 500, 502, 503, 504) and attempt + 1 < retries:
                last_err = "HTTP %s: %s" % (e.code, body)
                time.sleep(min(2.0 * (attempt + 1), 9))
                continue
            raise RuntimeError("token-exchange HTTP %s: %s" % (e.code, body))
        except Exception as e:
            last_err = str(e)
            time.sleep(1.5)
    raise RuntimeError("token-exchange не удался: %s" % last_err)


# --------------------------------------------------------------- IMAP-часть
SOCK_EXC = (imaplib.IMAP4.abort, ssl.SSLError, ConnectionError,
            OSError, EOFError, TimeoutError)
IMAP_HOST = "imap.yandex.com"
IMAP_PORT = 993


def exc_kind(e):
    """Категория сетевого сбоя — для лога переподключений."""
    s = str(e)
    if isinstance(e, TimeoutError) or "timed out" in s or "timeout" in s.lower():
        return "таймаут"
    if isinstance(e, ssl.SSLError):
        return "SSL"
    if isinstance(e, EOFError) or "EOF" in s:
        return "EOF"
    if isinstance(e, ConnectionError):
        return "TCP"
    return "сеть"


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


def imap_connect(user, token, timeout=SOCKET_TIMEOUT):
    """Соединение с явным SSL-контекстом (проверка сертификатов включена).
    Таймаут действует на все операции сокета (ТЗ: 30 с)."""
    ctx = ssl.create_default_context()
    try:
        conn = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=timeout, ssl_context=ctx)
    except TypeError:
        conn = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, ssl_context=ctx)
    try:
        conn.sock.settimeout(timeout)
    except Exception:
        pass
    try:
        conn.authenticate("XOAUTH2", lambda x: xoauth2_string(user, token).encode())
    except BaseException:
        disconnect(conn)
        raise
    return conn


def disconnect(conn):
    """Закрытие транспорта без CLOSE/EXPUNGE."""
    if conn is not None:
        try:
            conn.shutdown()
        except Exception:
            pass


def check_budget(deadline, conn=None):
    if deadline is None:
        return
    left = deadline - time.time()
    if left <= 0:
        raise TimeoutError("бюджет ящика исчерпан")
    if conn is not None and getattr(conn, "sock", None) is not None:
        conn.sock.settimeout(min(SOCKET_TIMEOUT, left))


def imap_reconnect(ctx):
    """Повторяем только операцию чтения целиком, включая EXAMINE."""
    disconnect(ctx.get("conn"))
    ctx["conn"] = None
    check_budget(ctx.get("deadline"))
    env = ctx["env"]
    ctx["token"] = service_token(env.get("YANDEX_SERVICE_APP_ID"),
                                 env.get("YANDEX_SERVICE_APP_SECRET"), ctx["user"])
    check_budget(ctx.get("deadline"))
    ctx["conn"] = imap_connect(ctx["user"], ctx["token"],
                               timeout=min(SOCKET_TIMEOUT, max(0.1, ctx.get("deadline", time.time()+SOCKET_TIMEOUT)-time.time())))


def imap_op(ctx, func, *a, **kw):
    """Не более одного переподключения за IMAP-проход ящика."""
    for attempt in range(2):
        check_budget(ctx.get("deadline"), ctx.get("conn"))
        timer = None
        sock = getattr(ctx.get("conn"), "sock", None)
        deadline = ctx.get("deadline")
        if sock is not None and deadline is not None:
            def interrupt_read(sock=sock):
                try:
                    sock.shutdown(socket.SHUT_RDWR)
                except OSError:
                    pass
            timer = threading.Timer(max(0, deadline - time.time()), interrupt_read)
            timer.daemon = True
            timer.start()
        try:
            return func(ctx["conn"], *a, **kw)
        except SOCK_EXC as e:
            disconnect(ctx.get("conn"))
            ctx["conn"] = None
            if attempt or ctx.get("reconnected"):
                raise
            ctx["reconnected"] = True
            log("  ! обрыв соединения (%s: %s) — переподключаюсь к %s"
                % (exc_kind(e), str(e), ctx["user"]), pr=False)
            check_budget(ctx.get("deadline"))
            imap_reconnect(ctx)
        finally:
            if timer is not None:
                timer.cancel()


def connect_box(user_email, env):
    """Контекст соединения ящика: conn/token/user/env. None — без сервисного
    приложения IMAP-часть недоступна (только аудит)."""
    app_id = env.get("YANDEX_SERVICE_APP_ID") or ""
    app_secret = env.get("YANDEX_SERVICE_APP_SECRET") or ""
    if not app_id or not app_secret:
        return None
    tok = service_token(app_id, app_secret, user_email)
    return {"conn": imap_connect(user_email, tok), "token": tok, "user": user_email, "env": env}


def list_folders(conn):
    """Список папок: [(raw_name, noselect)]. Папки с \\Noselect выбирать нельзя."""
    typ, data = conn.list()
    if typ != "OK" or not data:
        raise RuntimeError("LIST: %s %r" % (typ, data))
    out = []
    for line in data:
        if line is None:
            continue
        line = line.decode("utf-8", "replace") if isinstance(line, bytes) else str(line)
        m = re.match(r"\(([^)]*)\)\s+(\S+)\s+(.*)$", line)
        attrs = (m.group(1) if m else "")
        rest = (m.group(3) if m else line).strip()
        mm = re.match(r'"((?:[^"\\]|\\.)*)"\s*$', rest) or re.match(r'(\S+)\s*$', rest)
        if not mm or not m:
            raise RuntimeError("LIST: нераспознанный ответ %r" % line)
        name = mm.group(1).replace('\\"', '"').replace("\\\\", "\\")
        out.append((name, "noselect" in attrs.lower()))
    return out


def parse_msg(body):
    """Парсим с policy=default, иначе compat32 возвращает Header вместо str и
    ломает декодирование кириллических заголовков."""
    try:
        return email.message_from_bytes(body or b"", policy=email.policy.default)
    except Exception:
        return email.message_from_bytes(body or b"")


def decode_hdr(raw):
    if raw is None:
        return ""
    if isinstance(raw, str):
        # policy=default уже декодирует encoded-words и RFC 6532 в str:
        # без encoded-words возвращаем как есть, иначе — decode_header.
        if "=?" not in raw:
            return raw
        try:
            return "".join(
                txt.decode(enc or "utf-8", "replace") if isinstance(txt, bytes) else txt
                for txt, enc in email.header.decode_header(raw))
        except Exception:
            return raw
    try:
        out = ""
        for txt, enc in email.header.decode_header(raw):
            out += txt.decode(enc or "utf-8", "replace") if isinstance(txt, bytes) else txt
        return out
    except Exception:
        return str(raw)


def _read_uidvalidity(conn):
    """UIDVALIDITY выбранной папки через conn.response('UIDVALIDITY'). None —
    ответа нет (удаление запрещено)."""
    try:
        _typ, data = conn.response("UIDVALIDITY")
    except Exception:
        return None
    for v in (data or []):
        if isinstance(v, (bytes, bytearray)):
            m = re.search(rb"(\d+)", bytes(v))
            if m:
                return int(m.group(1)) or None
        if isinstance(v, int) and v > 0:
            return v
    return None


def quote_folder(folder):
    if "\r" in folder or "\n" in folder:
        raise ValueError("недопустимое имя папки")
    return '"' + folder.replace("\\", "\\\\").replace('"', '\\"') + '"'


def select_folder(conn, folder, readonly=False):
    """SELECT/EXAMINE -> (candidate | None, err, uidvalidity | None, exists | None).
    Реальный контракт imaplib: select возвращает ('OK', [b'35']) — это EXISTS;
    UIDVALIDITY приходит отдельным untagged-ответом через conn.response.
    CLOSE после поиска запрещён — выталкивает письма с флагом \\Deleted."""
    errs = []
    for candidate in (quote_folder(folder),):
        try:
            typ, data = conn.select(candidate, readonly=readonly)
            if typ == "OK":
                ex = None
                for ln in (data or []):
                    if isinstance(ln, (bytes, bytearray)):
                        s = bytes(ln)
                        me = re.search(rb"(\d+) EXISTS", s)
                        if me:
                            ex = int(me.group(1))
                        elif s.strip().isdigit():
                            ex = int(s.strip())
                return candidate, "", _read_uidvalidity(conn), ex
            errs.append("%s %r" % (typ, data))
        except SOCK_EXC:
            raise
        except Exception as e:
            errs.append(str(e))
    return None, "; ".join(errs), None, None


MONTHS = {"jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
          "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12}
MONTHS_ABBR = ("Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")


def parse_internaldate(s):
    """INTERNALDATE ('21-Dec-2026 12:30:01 +0300') -> datetime UTC-aware.
    День может быть без ведущего нуля — разбирается регэкспом \\d{1,2}."""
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


def idate_msk_day(dt):
    """Локальный день INTERNALDATE в формате IMAP ('01-Dec-2026'); локаль не
    используется — MONTHS_ABBR задаёт английские сокращения явно."""
    m = dt.astimezone(MSK)
    return "%02d-%s-%04d" % (m.day, MONTHS_ABBR[m.month - 1], m.year)


def imap_date_next(since_date):
    """'21-Dec-2026' -> '22-Dec-2026' (верхняя граница BEFORE)."""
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


def day_span(since_date, before=None):
    """Дни IMAP-формата от since_date до before (before не включается), до 5 дней.
    Резервный скан проверяет весь диапазон дат, включая соседние дни."""
    days = []
    m = re.match(r"(\d{1,2})-(\w{3})-(\d{4})$", (since_date or "").strip())
    if not m:
        return []
    try:
        cur = datetime(int(m.group(3)), MONTHS[m.group(2).lower()], int(m.group(1)))
        end = cur + timedelta(days=1)
        mb = re.match(r"(\d{1,2})-(\w{3})-(\d{4})$", (before or "").strip())
        if mb:
            end = datetime(int(mb.group(3)), MONTHS[mb.group(2).lower()], int(mb.group(1)))
    except (ValueError, KeyError):
        return []
    while cur < end and len(days) < 5:
        days.append("%02d-%s-%04d" % (cur.day, MONTHS_ABBR[cur.month - 1], cur.year))
        cur += timedelta(days=1)
    return days


def imap_range_for(dt_utc):
    """(since, before) для SEARCH с учётом часового пояса: письмо около полуночи
    (00:xx или 23:xx МСК) — диапазон расширяется на соседний день."""
    m = dt_utc.astimezone(MSK)
    since_dt = m - timedelta(days=1) if m.hour == 0 else m
    before_dt = m + timedelta(days=2) if m.hour >= 23 else m + timedelta(days=1)
    return idate_msk_day(since_dt), idate_msk_day(before_dt)


def match_audit_folder(audit_name, folders):
    """Папка из аудита -> raw-имя в IMAP: алиасы, точное совпадение без регистра
    или последний сегмент вложенного пути (|, /, .)."""
    want = (audit_name or "").strip().strip("|/").strip()
    if not want:
        return None
    low = want.lower()
    if low in AUDIT_FOLDER_ALIASES:
        return AUDIT_FOLDER_ALIASES[low]
    exact = [raw for raw, noselect in folders if not noselect
             and decode_mod_utf7(raw).strip() == want]
    if len(exact) == 1:
        return exact[0]
    narrowed = [raw for raw, noselect in folders if not noselect
                and decode_mod_utf7(raw).strip().lower() == low]
    return narrowed[0] if len(narrowed) == 1 else None


# --------------------------------------------------------------- поиск письма
FETCH_SPEC = "(UID FLAGS INTERNALDATE BODY.PEEK[HEADER.FIELDS (MESSAGE-ID FROM SUBJECT DATE)])"


def parse_fetch(data):
    """imaplib может вернуть [(metadata, literal), b' UID ... )'].
    Присоединяем хвост только к предыдущему literal, не к следующему письму."""
    records = []
    for item in data or ():
        if isinstance(item, tuple) and len(item) == 2:
            if isinstance(item[0], bytes) and isinstance(item[1], bytes):
                records.append([item[0], item[1]])
        elif isinstance(item, bytes) and records and not re.match(rb"^\d+ \(", item):
            records[-1][0] += b" " + item
    out = []
    for meta, body in records:
        mu = re.search(rb"\bUID (\d+)\b", meta)
        mf = re.search(rb"\bFLAGS \(([^)]*)\)", meta)
        mi = re.search(rb'\bINTERNALDATE "([^"]+)"', meta)
        idate = parse_internaldate(mi.group(1).decode("ascii", "replace")) if mi else None
        if not mu or not mf or not idate:
            continue
        frag = parse_msg(body)
        out.append({"uid": mu.group(1).decode("ascii"),
                    "flags": mf.group(1).decode("ascii", "replace"), "idate": idate,
                    "mid": norm_mid(frag.get("Message-ID") or ""),
                    "from": decode_hdr(frag.get("From", "")),
                    "subject": decode_hdr(frag.get("Subject", "")),
                    "date": str(frag.get("Date", "") or "")})
    return out


def fetch_detail(conn, uids, deadline=None):
    """UID FETCH: проверяем, что ответ содержит каждый запрошенный UID."""
    out, partial = [], False
    for i in range(0, len(uids), FETCH_BATCH):
        if deadline and time.time() >= deadline:
            return out, True
        check_budget(deadline, conn)
        batch = [u.decode("ascii") if isinstance(u, bytes) else str(u)
                 for u in uids[i:i + FETCH_BATCH]]
        if not all(re.fullmatch(r"[1-9]\d*", u) for u in batch):
            return out, True
        try:
            typ, data = conn.uid("FETCH", ",".join(batch), FETCH_SPEC)
        except SOCK_EXC:
            raise
        except Exception:
            partial = True
            continue
        items = parse_fetch(data) if typ == "OK" else []
        expected = set(batch)
        valid = [it for it in items if it["uid"] in expected]
        if {it["uid"] for it in valid} != expected:
            partial = True
        out.extend(valid)
    return list({it["uid"]: it for it in out}.values()), partial


def search_candidates(conn, since_date, before, subject):
    """Метод 1: UID SEARCH CHARSET UTF-8 SINCE <день> BEFORE <день+1> SUBJECT.
    Кириллическая тема — через встроенные литералы imaplib (conn.literal).
    SEARCH ALL/TEXT/FROM/HEADER не используются. (uids | None, причина)."""
    if not subject:
        return None, "нет темы"
    try:
        conn.literal = subject.encode("utf-8")
        criteria = ("ON", since_date) if imap_date_next(since_date) == before else ("SINCE", since_date, "BEFORE", before)
        typ, data = conn.uid("SEARCH", "CHARSET", "UTF-8", *criteria, "SUBJECT")
    except SOCK_EXC:
        raise
    except Exception as e:
        return None, str(e)[:120]
    finally:
        conn.literal = None
    if typ != "OK":
        return None, "%s %r" % (typ, data)
    if not data or not isinstance(data[0], bytes):
        return None, "некорректный ответ SEARCH"
    return data[0].split(), ""


def search_by_date(conn, since_date, before):
    """Метод 2: UID SEARCH SINCE <день> BEFORE <день+1>. Открытый SINCE без
    BEFORE запрещён. (uids | None, причина)."""
    try:
        criteria = ("ON", since_date) if imap_date_next(since_date) == before else ("SINCE", since_date, "BEFORE", before)
        typ, data = conn.uid("SEARCH", *criteria)
    except SOCK_EXC:
        raise
    except Exception as e:
        return None, str(e)[:120]
    if typ != "OK":
        return None, "%s %r" % (typ, data)
    if not data or not isinstance(data[0], bytes):
        return None, "некорректный ответ SEARCH"
    return data[0].split(), ""


def fallback_scan(conn, exists, msgid, since_date, before=None, deadline=None):
    """Ограниченный FETCH по sequence numbers. Не фильтруем INTERNALDATE:
    перемещение/импорт могут изменить дату. UID из ответа, не из номера."""
    hits, scanned, seen_uids = [], 0, set()
    hi = exists
    if hi == 0:
        return [], True, 0, None
    log("  SEARCH недоступен/неполон — FETCH хвоста (до %d сообщений)" % SCAN_MAX, pr=False)
    while hi > 0 and scanned < SCAN_MAX:
        if deadline and time.time() >= deadline:
            return hits, False, scanned, "бюджет ящика исчерпан"
        check_budget(deadline, conn)
        lo = max(1, hi - min(FETCH_BATCH, SCAN_MAX - scanned) + 1)
        rng = "%d:%d" % (lo, hi)
        try:
            typ, data = conn.fetch(rng, FETCH_SPEC)
        except SOCK_EXC:
            raise
        except Exception as e:
            return hits, False, scanned, "FETCH %s: %s" % (rng, e)
        items = parse_fetch(data) if typ == "OK" else []
        new = [it for it in items if it["uid"] not in seen_uids]
        for it in new:
            seen_uids.add(it["uid"])
            if it["mid"] == msgid:
                hits.append(it)
        scanned += len(new)
        if len(new) != hi - lo + 1 or len({it["uid"] for it in new}) != len(new):
            return hits, False, scanned, "неполный FETCH %s: %s %d/%d" % (rng, typ, len(new), hi-lo+1)
        hi = lo - 1
        # Для найденного письма дальнейший хвостовой скан не нужен; охват неполный.
        if hits and hi > 0:
            return hits, False, scanned, "найдено в хвосте; остальные сообщения не проверены"
    return hits, hi == 0, scanned, None if hi == 0 else "лимит скана (%d писем)" % scanned


def search_folder_instances(conn, folder, msgid, since_date, before, subject, deadline=None):
    """Быстрый SEARCH по теме, затем дата. FETCH-скан только при ошибках
    или противоречии SEARCH/FETCH; успешная дата без совпадений — проверка
    именно диапазона INTERNALDATE, а не всего существующего ящика."""
    if deadline and time.time() >= deadline:
        return [], False, None, "бюджет ящика исчерпан"
    check_budget(deadline, conn)
    sel, err, uv, exists = select_folder(conn, folder, readonly=True)
    if sel is None:
        return [], False, uv, "EXAMINE: %s" % err
    log("  EXAMINE %s: EXISTS=%s UIDVALIDITY=%s" % (decode_mod_utf7(folder), exists, uv), pr=False)
    if exists == 0:
        return [], True, uv, ""
    hits = {}
    uids1 = None
    if subject:
        check_budget(deadline, conn)
        uids1, err1 = search_candidates(conn, since_date, before, subject)
        if uids1:
            log("  SEARCH по дате+теме: %d кандидатов" % len(uids1), pr=False)
            items, partial = fetch_detail(conn, uids1, deadline)
            hits.update((it["uid"], it) for it in items if it["mid"] == msgid)
            if hits and not partial:
                return list(hits.values()), True, uv, ""
        elif uids1 is None:
            log("  SEARCH тема: %s" % err1, pr=False)
    if deadline and time.time() >= deadline:
        return list(hits.values()), False, uv, "бюджет ящика исчерпан"
    check_budget(deadline, conn)
    uids2, err2 = search_by_date(conn, since_date, before)
    if uids2 is not None:
        log("  SEARCH по дате: %d кандидатов" % len(uids2), pr=False)
        items, partial = fetch_detail(conn, uids2, deadline)
        hits.update((it["uid"], it) for it in items if it["mid"] == msgid)
        if not partial and set(uids1 or ()) <= set(uids2):
            return list(hits.values()), True, uv, ""
    else:
        log("  SEARCH дата: %s" % err2, pr=False)
    if exists is None:
        return list(hits.values()), False, uv, "неизвестен EXISTS"
    fh, done, scanned, stop = fallback_scan(conn, exists, msgid, since_date, before, deadline)
    hits.update((h["uid"], h) for h in fh)
    log("  FETCH хвоста: %d заголовков; %s" % (scanned, stop or "проверка завершена"), pr=False)
    return list(hits.values()), done, uv, stop or ""


# --------------------------------------------------------------- удаление
def delete_instance(conn, folder_raw, uid, want_uv, card, dry_run):
    """Адресное удаление с полными проверками (ТЗ 10). Статусы: DELETED /
    DELETE_MARKED / DELETE_FAILED / DELETE_UNKNOWN / RETRY_SEARCH / DRY_RUN.
    Перед удалением: SELECT на запись (без CLOSE), сверка UIDVALIDITY,
    повторный FETCH по UID, точная сверка Message-ID, отправителя, темы и
    INTERNALDATE (точное совпадение). CLOSE и общий EXPUNGE запрещены. Без UIDPLUS — отказ.
    Обрыв во время STORE/EXPUNGE -> DELETE_UNKNOWN (повтор вслепую запрещён).
    dry-run: любые изменения запрещены; проверки чтением выполняются до отметки."""
    if dry_run:
        return "DRY_RUN", "dry-run: письмо проверено, изменений нет"
    if not want_uv:
        return "DELETE_FAILED", "исходный UIDVALIDITY неизвестен — удаление запрещено"
    sel, err, uv, _ = select_folder(conn, folder_raw, readonly=False)
    if sel is None:
        return "DELETE_FAILED", "SELECT папки не удался: %s" % err
    if uv is None:
        return "DELETE_FAILED", ("UIDVALIDITY недоступен — принадлежность UID не "
                                  "подтверждена, удаление запрещено")
    if want_uv and uv != want_uv:
        return "RETRY_SEARCH", ("UIDVALIDITY изменился (%s -> %s) — нужен повторный поиск"
                                % (want_uv, uv))
    caps = getattr(conn, "capabilities", ())
    if b"UIDPLUS" not in caps and "UIDPLUS" not in caps:
        return "DELETE_FAILED", ("сервер не поддерживает UIDPLUS — адресное удаление "
                                 "невозможно (общий EXPUNGE запрещён)")
    try:
        items, partial = fetch_detail(conn, [uid])
    except SOCK_EXC:
        return "DELETE_FAILED", "обрыв до удаления — STORE не выполнялся"
    except Exception as e:
        return "DELETE_FAILED", "проверка перед удалением: %s" % e
    if partial or len(items) != 1 or items[0]["uid"] != uid:
        return "DELETE_FAILED", "не удалось подтвердить UID=%s" % uid
    item = items[0]
    mid = item["mid"]
    if mid != card["msgid"]:
        return "DELETE_FAILED", ("Message-ID письма (%s) не совпал с аудитом (%s) — "
                                 "удаление ЗАПРЕЩЕНО" % (mid or "—", card["msgid"]))
    from_addr = email.utils.parseaddr(item["from"])[1].strip().lower()
    if card.get("sender_email") and from_addr != card["sender_email"]:
        return "DELETE_FAILED", ("отправитель письма (%s) не совпал с аудитом (%s) — "
                                 "удаление ЗАПРЕЩЕНО" % (from_addr or "—", card["sender_email"]))
    if card.get("subject") and card["subject"].lower() not in item["subject"].lower():
        return "DELETE_FAILED", ("тема письма (%r) не содержит тему аудита — "
                                 "удаление ЗАПРЕЩЕНО" % item["subject"])
    idate = item["idate"]
    if card.get("idate") and idate != card["idate"]:
        return "DELETE_FAILED", ("INTERNALDATE письма (%s МСК) расходится с проверенной "
                                 "датой (%s) — удаление запрещено"
                                 % (idate.astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S"),
                                    card["idate"].astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S")))
    try:
        typ, _ = conn.uid("STORE", uid, "+FLAGS.SILENT", "(\\Deleted)")
        if typ != "OK":
            return "DELETE_FAILED", "STORE \\Deleted отклонён (uid=%s)" % uid
        try:
            typ, _ = conn.uid("EXPUNGE", uid)
        except SOCK_EXC:
            return "DELETE_UNKNOWN", "STORE выполнен, EXPUNGE оборвался — результат неопределён"
        if typ != "OK":
            return "DELETE_MARKED", ("STORE выполнен, UID EXPUNGE отклонён — письмо может "
                                     "остаться помеченным \\Deleted до следующего EXPUNGE")
    except SOCK_EXC:
        return "DELETE_UNKNOWN", "обрыв во время STORE/EXPUNGE — результат неопределён"
    except Exception as e:
        return "DELETE_UNKNOWN", "ошибка удаления (uid=%s): %s" % (uid, str(e)[:80])
    try:
        typ, data = conn.uid("FETCH", uid, "(UID)")
        gone = typ == "OK" and bool(data) and all(it in (None, b"") for it in data)
        if not gone:
            return "DELETE_UNKNOWN", "не подтверждено отсутствие uid=%s после EXPUNGE" % uid
    except SOCK_EXC:
        return "DELETE_UNKNOWN", "не удалось проверить отсутствие письма после EXPUNGE"
    except Exception as e:
        return "DELETE_UNKNOWN", "ошибка проверки после EXPUNGE: %s" % str(e)[:80]
    return "DELETED", ""


def show_card(rec, folder_raw, info, uv):
    """Краткий результат в консоли; полные данные для диагностики — в журнале."""
    seen = "Прочитано" if "\\Seen" in info["flags"] else "Не прочитано"
    folder = decode_mod_utf7(folder_raw)
    dt = info["idate"].astimezone(MSK).strftime("%Y-%m-%d %H:%M:%S") if info["idate"] else "—"
    log("  Найдено: %s | %s | %s | Получено: %s" % (rec["email"], folder, seen, dt))
    log("  Отправитель: %s | Тема: %s | Дата: %s | Message-ID: %s | UID: %s | UIDVALIDITY: %s"
        % (info["from"], info["subject"], info["date"], info["mid"], info["uid"], uv), pr=False)


# -------------------------------------------------------- экземпляры письма
def collect_mids(events, msgid):
    """mid'ы экземпляров письма в ящике, включая копии (message_copy + destMid).
    msgId сравнивается точно (norm_mid)."""
    mids = {e.get("mid") for e in events
            if norm_mid(e.get("msgId")) == msgid and e.get("mid")}
    changed = True
    while changed:
        changed = False
        for e in events:
            if (e.get("eventType") == "message_copy" and e.get("mid") in mids
                    and e.get("destMid") and e.get("destMid") not in mids):
                mids.add(e.get("destMid"))
                changed = True
    return mids


def event_folder(e):
    """Папка события: приоритет у folderType (системная), иначе folderName."""
    ft = (e.get("folderType") or "").strip().lower()
    if ft in FOLDER_TYPE_MAP:
        return FOLDER_TYPE_MAP[ft]
    return (e.get("folderName") or "").strip()


def copy_dest_folder(e):
    """Папка создаваемой копии (message_copy): destFolderType/destFolderName;
    иначе None (местоположение копии неизвестно)."""
    ft = (e.get("destFolderType") or "").strip().lower()
    if ft in FOLDER_TYPE_MAP:
        return FOLDER_TYPE_MAP[ft]
    return (e.get("destFolderName") or "").strip() or None


def _ev_dt(e):
    """Дата события с отказоустойчивым разбором (непарсимая — в самое начало)."""
    try:
        return parse_iso(e.get("date"))
    except Exception:
        return datetime.min.replace(tzinfo=timezone.utc)


def instances_in_box(events, msgid):
    """Экземпляры письма (mid) в ящике с последним известным местоположением.
    События сортируются по фактической дате. Копия (message_copy + destMid) —
    ОТДЕЛЬНЫЙ экземпляр: удаление копии не означает удаление оригинала.
    Возвращает список {mid, purged, folder, last} (last = (тип, время МСК))."""
    mids = collect_mids(events, msgid)
    ev = sorted(events, key=_ev_dt)
    out = []
    for mid in sorted(mids):
        sev = [e for e in ev if e.get("mid") == mid]
        cp = next((e for e in ev if e.get("eventType") == "message_copy"
                   and e.get("destMid") == mid), None)
        loc = next((e for e in reversed(sev) if e.get("eventType") in LOCATION_TYPES), None)
        lt = loc.get("eventType") if loc else ("message_copy" if cp else "")
        folder = None
        if lt != "message_purge":
            if loc:
                folder = event_folder(loc) or None
                if lt == "message_trash":
                    folder = "Trash"
                elif lt == "message_spam":
                    folder = "Spam"
                # Если последнее перемещение без папки, не выдаём старую папку за актуальную.
            elif cp:
                folder = copy_dest_folder(cp)
        out.append({"mid": mid, "purged": lt == "message_purge",
                    "folder": folder,
                    "last": (lt, msk_str((loc or cp or {}).get("date")))})
    return out


def short_audit_note(rec):
    """Короткое описание статуса ящика по событиям окна ±3 мин."""
    inst = rec["instances"]
    if not inst:
        return "события приёма не найдены"
    purged = [i for i in inst if i["purged"]]
    alive = [i for i in inst if not i["purged"]]
    parts = []
    if purged:
        parts.append("Удалено: %d" % len(purged))
    if alive:
        parts.append("Экземпляров: %d" % len(alive))
    if any(i["last"][0] == "message_copy" for i in inst):
        parts.append("копия")
    if any(i["last"][0] in ("message_move", "message_trash", "message_spam") for i in inst):
        parts.append("перемещение")
    return "; ".join(parts)


# ---------------------------------------------------------------- интерактив
def ask(prompt, auto_yes):
    if auto_yes:
        return True
    ans = input(prompt).strip().lower()
    return ans in ("y", "yes", "д", "да")


def ask_missing(args):
    if not args.from_q:
        while True:
            v = input("Укажите Email отправителя: ").strip()
            if EMAIL_RE.match(v):
                args.from_q = v
                break
            print("  Похоже не email — повторите ввод (напр. user@example.com)")
    for attr, prompt in (("start", "Время поиска От (ГГГГ-ММ-ДД ЧЧ:ММ): "),
                         ("end", "Время поиска До (ГГГГ-ММ-ДД ЧЧ:ММ): "),
                         ("subject", "Тема (или часть темы): ")):
        while not getattr(args, attr):
            v = input(prompt).strip()
            if v:
                setattr(args, attr, v)


def _first_email(s):
    """Первый email из строки From (сравнение отправителя как email, не подстрока)."""
    addr = email.utils.parseaddr(s or "")[1].lower()
    return addr if EMAIL_RE.fullmatch(addr) else ""


def show_anchor(e):
    """Карточка якорного письма (ТЗ 3): дата, отправитель, тема, Message-ID, получатели."""
    print("Дата      : %s (%s МСК)" % (e.get("date"), msk_str(e.get("date"))))
    print("Отправитель: %s" % (e.get("from") or "—"))
    print("Тема      : %s" % (e.get("subject") or "(пусто)"))
    print("Message-ID: %s" % (e.get("msgId") or "—"))
    if e.get("_recv_boxes"):
        print("Получатели: %s" % ", ".join(e["_recv_boxes"]))
    else:
        print("Получатели: %s" % (e.get("to") or "—"))
        if e.get("cc"):
            print("Копия(Cc) : %s" % e["cc"])
        if e.get("bcc"):
            print("Скрытая(B): %s" % e["bcc"])
    print("")


def pick_anchor(cands, auto_yes):
    """Выбор якорного письма. --yes при нескольких кандидатах: отказ
    (письмо выбирает оператор, а не флаг)."""
    if not cands:
        return None
    if len(cands) == 1:
        show_anchor(cands[0])
        if auto_yes or ask("Это то письмо? [y/N]: ", False):
            return cands[0]
        return None
    print("Найдено %d кандидатов:" % len(cands))
    for i, e in enumerate(cands, 1):
        show_anchor(e)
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


# -------------------------------------------------- этапы 2–3: якорь и получатели
def collect_recipients(org, token, anchor, groups, msgid, anchor_dt, sender_email,
                       sender_uid, dmap, dcanon, skip_emails, skip_uids):
    """Этап 3: получатели и начальные папки (окно ±3 мин относительно якоря).
    Внутренний отправитель: получатели из To/CC/Bcc send-событий + каталог;
    внешний: получатели из приёмов по точному Message-ID. Один запрос на 7 типов
    событий с includeUids (внутренний) или без него (внешний). Возвращает
    (recs, external, skipped); recs: uid -> {email, uid, recv_iso, mid0, folder,
    folder_guess, instances, hits, checked, incomplete, imap_err, result, folders,
    audit_note, seen_mids}. Полная история НЕ запрашивается (ТЗ 4)."""
    after3 = iso_utc(anchor_dt - timedelta(minutes=3))
    before3 = iso_utc(anchor_dt + timedelta(minutes=3))
    recs, external, skipped = {}, [], []
    uid_set = set(dmap.values())

    def add_recipient(addr, uid, recv_ev=None):
        canon = dcanon.get(uid) or addr
        if addr and addr != canon:
            log("  (%s — алиас uid=%s, канонический адрес: %s)" % (addr, uid, canon), pr=False)
        if uid not in recs:
            recs[uid] = {
                "email": canon, "uid": uid, "external": False, "skip": False,
                "recv_iso": (recv_ev or {}).get("date"),
                "mid0": (recv_ev or {}).get("mid"),
                "folder": event_folder(recv_ev) if recv_ev else None,
                "folder_guess": not recv_ev or not event_folder(recv_ev),
                "instances": [], "hits": [], "checked": set(), "incomplete": set(),
                "imap_err": None, "result": None, "folders": [],
                "audit_note": "", "seen_mids": set(),
            }
        elif recv_ev is not None:
            rec = recs[uid]
            if not rec["recv_iso"]:
                rec["recv_iso"] = recv_ev.get("date")
                rec["mid0"] = recv_ev.get("mid") or rec["mid0"]
                rec["folder"] = event_folder(recv_ev)
                rec["folder_guess"] = False

    if sender_uid:
        q_send = {"types": ("mailbox_send",), "includeUids": (sender_uid,),
                  "afterDate": after3, "beforeDate": before3}
        extra = audit_query(org, token, q_send, client_uids={sender_uid}, client_types={"mailbox_send"})
        sends = [e for e in extra if e.get("eventType") == "mailbox_send"
                 and norm_mid(e.get("msgId")) == msgid and norm_uid(e.get("userUid")) == sender_uid]
        sends = sends or groups.get(msgid, [])
        for e in sends:
            for field in ("to", "cc", "bcc"):
                for m in EMAIL_RE.findall(e.get(field) or ""):
                    addr = m.lower()
                    uid = dmap.get(addr)
                    if uid is None:
                        if addr not in external:
                            external.append(addr)
                        continue
                    if addr in skip_emails or uid in skip_uids:
                        if addr not in skipped:
                            skipped.append(addr)
                        continue
                    add_recipient(addr, uid)
        log("Отправок письма (send-события): %d; внутренних получателей: %d; внешних: %d"
            % (len(sends), len(recs), len(external)), pr=False)
        q = {"types": STAGE4_TYPES, "afterDate": after3, "beforeDate": before3,
             "includeUids": tuple(recs)}
        events = audit_query(org, token, q, client_uids=set(recs), client_types=set(STAGE4_TYPES)) if recs else []
    else:
        q = {"types": STAGE4_TYPES, "afterDate": after3, "beforeDate": before3}
        events = audit_query(org, token, q, client_types=set(STAGE4_TYPES))
        for e in events:
            if e.get("eventType") != "message_receive" or norm_mid(e.get("msgId")) != msgid:
                continue
            uid = norm_uid(e.get("userUid"))
            em = (e.get("userLogin") or "").lower()
            if not uid:
                continue
            if uid not in uid_set:
                log("  (%s uid=%s не принадлежит организации — пропущен)" % (em, uid), pr=False)
                continue
            if em in skip_emails or uid in skip_uids:
                if em not in skipped:
                    skipped.append(em)
                continue
            add_recipient(em, uid, recv_ev=e)
    log("Окно ±3 мин: %d событий (приём/перемещение/копия/корзина/спам/purge)" % len(events), pr=False)
    by_uid = {}
    for e in events:
        nu = norm_uid(e.get("userUid"))
        if nu:
            by_uid.setdefault(nu, []).append(e)
    for uid, evs in by_uid.items():
        if uid not in recs:
            continue
        rec = recs[uid]
        rec["instances"] = instances_in_box(evs, msgid)
        rec_evs = sorted([e for e in evs if e.get("eventType") == "message_receive"
                          and norm_mid(e.get("msgId")) == msgid], key=_ev_dt)
        if rec_evs:
            first = rec_evs[0]
            rec["recv_iso"] = first.get("date") or rec["recv_iso"]
            rec["mid0"] = first.get("mid") or rec["mid0"]
            if not rec["folder"]:
                rec["folder"] = event_folder(first)
                rec["folder_guess"] = False
        # Папка этапа 4 — последнее известное местоположение экземпляра приёма:
        # приём в INBOX, затем move/trash — текущая папка.
        inst0 = next((i for i in rec["instances"] if i["mid"] == rec["mid0"]),
                     rec["instances"][0] if rec["instances"] else None)
        if inst0 is not None and inst0["folder"]:
            rec["folder"] = inst0["folder"]
        rec["folder_guess"] = not bool(rec["folder"])
        rec["audit_note"] = short_audit_note(rec)
    if external:
        log("Внешние получатели (в статистику, IMAP не проверяется): %s" % ", ".join(sorted(external)), pr=False)
    if skipped:
        log("Пропущены ящики из SKIP-списка: %s" % ", ".join(sorted(set(skipped))), pr=False)
    return recs, external, skipped


def recipient_counts(recs, external, skipped):
    parts = ["Внутренних: %d" % len(recs)]
    if external:
        parts.append("Внешних: %d" % len(external))
    if skipped:
        parts.append("Исключённых: %d" % len(skipped))
    return "; ".join(parts)


def prelim_table(recs, external, skipped, stage3_start):
    log("ПРЕДВАРИТЕЛЬНАЯ СТАТИСТИКА")
    rows = []
    for r in sorted(recs.values(), key=lambda r: r["email"]):
        folder = r["folder"] or ("INBOX (предположение)" if r["folder_guess"] else "—")
        rows.append((r["email"], msk_str(r["recv_iso"]) if r["recv_iso"] else "—",
                     folder, r["audit_note"]))
    rows.extend((em, "—", "—", R_EXTERNAL) for em in sorted(external))
    rows.extend((em, "—", "—", R_SKIPPED) for em in sorted(skipped))
    table(("Получатель", "Время получения", "Папка", "По данным аудита"), rows)
    log("%s; известных экземпляров: %d" %
        (recipient_counts(recs, external, skipped), sum(len(r["instances"]) for r in recs.values())))
    log("Запросов API: %d; этап 3: %.1f с" % (API_CALLS[0], time.time() - stage3_start), pr=False)


# ------------------------------------------------- этапы 4–6: IMAP-обработка
def safe_delete(ctx, folder_raw, uid, want_uv, card, dry_run):
    """Удаление без слепого повтора: обрыв соединения во время операции —
    результат неопределён, повтор не выполняется (ТЗ 10)."""
    try:
        return delete_instance(ctx["conn"], folder_raw, uid, want_uv, card, dry_run)
    except SOCK_EXC as e:
        return "DELETE_UNKNOWN", ("обрыв соединения при удалении — результат "
                                  "неопределён (%s)" % exc_kind(e))
    except Exception as e:
        return "DELETE_FAILED", "ошибка удаления: %s" % str(e)[:80]


DEL_RES = {"DRY_RUN": R_FOUND_DRY, "DELETED": R_DELETED,
           "DELETE_MARKED": R_DEL_UNKNOWN, "DELETE_FAILED": R_DEL_ERR,
           "DELETE_UNKNOWN": R_DEL_UNKNOWN}
DELETE_LABELS = {**DEL_RES, "RETRY_SEARCH": "Повторный поиск",
                 "DECLINED": R_DECLINED, "ALREADY_PURGED": R_PURGED,
                 "SEARCH_FAILED": R_INCOMPLETE}


def handle_hit(ctx, rec, folder_raw, info, uv, yes, dry_run, msgid, sender_email, subject):
    """Карточка, подтверждение, удаление одного экземпляра. Возвращает статус
    удаления (или None — дубль, уже обработан)."""
    if any(h["uid"] == info["uid"] and h["folder"] == folder_raw and h["uv"] == uv for h in rec["hits"]):
        return None
    show_card(rec, folder_raw, info, uv)
    if not dry_run and not (yes or ask("Удалить это письмо? [y/N]: ", yes)):
        log("  Отказ пользователя — экземпляр остаётся.", pr=False)
        rec["hits"].append({**info, "folder": folder_raw, "uv": uv,
                            "res": R_DECLINED, "reason": ""})
        return "DECLINED"
    card = {"msgid": msgid, "sender_email": sender_email, "subject": subject,
            "idate": info["idate"]}
    log("  Найдено: %s / %s / UID=%s / UIDVALIDITY=%s / %s" % (rec["email"], folder_raw, info["uid"], uv, "прочитано" if "\\Seen" in info["flags"] else "не прочитано"), pr=False)
    try:
        check_budget(ctx.get("deadline"), ctx.get("conn"))
    except TimeoutError as e:
        rec["hits"].append({**info, "folder": folder_raw, "uv": uv, "res": R_DEL_ERR, "reason": str(e)})
        return "DELETE_FAILED"
    try:
        st, reason = safe_delete(ctx, folder_raw, info["uid"], uv, card, dry_run)
    except KeyboardInterrupt:
        rec["hits"].append({**info, "folder": folder_raw, "uv": uv, "res": R_DEL_UNKNOWN, "reason": "Ctrl+C при удалении"})
        rec["result"] = R_DEL_UNKNOWN
        raise
    if st == "RETRY_SEARCH":
        log("  %s: %s" % (DELETE_LABELS.get(st, R_DEL_ERR), reason))
        return st
    res = DEL_RES.get(st, R_DEL_ERR)
    log("  %s%s" % (DELETE_LABELS.get(st, R_DEL_ERR), ": " + reason if reason else ""),
        pr=st in ("DELETE_FAILED", "DELETE_MARKED", "DELETE_UNKNOWN"))
    rec["hits"].append({**info, "folder": folder_raw, "uv": uv, "res": res, "reason": reason})
    return st


def extended_audit(rec, org, token, msgid, anchor_dt):
    """Расширенный аудит для проблемного ящика (ТЗ 8): includeUids только этого
    получателя, afterDate = приём − 3 мин, beforeDate = сейчас, типы
    EXTENDED_TYPES (включая message_seen). Обновляет экземпляры (в т.ч. purge)
    и статусы прочтения. Отсутствие события НЕ считается подтверждением удаления.
    События фильтруются по мере получения страниц."""
    base = parse_iso(rec["recv_iso"]) if rec["recv_iso"] else anchor_dt
    params = {"types": EXTENDED_TYPES,
              "afterDate": iso_utc(base - timedelta(minutes=3)),
              "beforeDate": iso_utc(rec.get("audit_before", datetime.now(timezone.utc))),
              "includeUids": (rec["uid"],)}
    evs = audit_query(org, token, params, client_uids={rec["uid"]}, client_types=set(EXTENDED_TYPES))
    inst = instances_in_box(evs, msgid)
    if inst:
        by_mid = {i["mid"]: i for i in rec["instances"]}
        by_mid.update((i["mid"], i) for i in inst)
        rec["instances"] = list(by_mid.values())
    mids = {i["mid"] for i in rec["instances"]}
    read = {}
    for e in sorted(evs, key=_ev_dt):
        if e.get("mid") in mids and e.get("eventType") in ("message_seen", "message_unseen"):
            read[e["mid"]] = e["eventType"] == "message_seen"
    rec["seen_mids"] = {mid for mid, seen in read.items() if seen}
    rec["unseen_mids"] = {mid for mid, seen in read.items() if not seen}
    log("  расширенный аудит: %d событий; экземпляров: %d; удалено: %d; прочитано: %d"
        % (len(evs), len(rec["instances"]),
           len([i for i in rec["instances"] if i["purged"]]), len(rec["seen_mids"])), pr=False)


def live_instances(rec):
    return [i for i in rec["instances"] if not i["purged"]]


def needs_audit(rec):
    if rec["instances"] and not live_instances(rec) and not rec["hits"]:
        return False
    return (len(rec["hits"]) < max(len(live_instances(rec)), 1)
            or bool(rec["incomplete"] or rec.get("imap_err")))


def check_folder(ctx, rec, raw, msgid, since, before, subject, sender_email, yes, dry_run):
    """Один поиск папки. При смене UIDVALIDITY — полный повтор и новое
    подтверждение, без использования старого UID."""
    rec.setdefault("attempted", set()).add(raw)
    for attempt in range(2):
        check_budget(ctx.get("deadline"))
        hits, complete, uv, err = imap_op(ctx, search_folder_instances,
                                         raw, msgid, since, before, subject, ctx.get("deadline"))
        log("  Папка %s: найдено %d; проверка %s%s" % (decode_mod_utf7(raw), len(hits),
            "завершена" if complete else "неполная", (": " + err) if err else ""), pr=False)
        if complete:
            rec["checked"].add(raw)
            rec["incomplete"] = {x for x in rec["incomplete"] if x[0] != raw}
        else:
            rec["incomplete"].add((raw, err))
        retry = False
        for info in hits:
            check_budget(ctx.get("deadline"), ctx.get("conn"))
            st = handle_hit(ctx, rec, raw, info, uv, yes, dry_run,
                            msgid, sender_email, subject)
            if st == "RETRY_SEARCH":
                rec["checked"].discard(raw)
                retry = True
                break
            if st in ("DELETE_UNKNOWN", "DELETE_MARKED"):
                raise RuntimeError("удаление не подтверждено; дальнейшие операции остановлены")
        if not retry:
            return
    rec["incomplete"].add((raw, "UIDVALIDITY повторно изменился; удаление не выполнено"))


def process_box(rec, org, audit_token, env, msgid, sender_email, subject, anchor_dt,
                yes, dry_run, defer_audit=False):
    """Сначала IMAP. В общем запуске длинный аудит отложен до завершения
    IMAP-прохода по всем получателям."""
    rec["t0"] = time.time()
    rec["audit_before"] = datetime.now(timezone.utc)
    rec["imap_err"], rec["incomplete"] = None, set()
    if rec.get("external") or rec.get("skip"):
        return R_EXTERNAL if rec.get("external") else R_SKIPPED
    if rec["instances"] and not live_instances(rec):
        log("  %s: все известные экземпляры уже удалены по короткому аудиту" % rec["email"], pr=False)
        return R_PURGED
    ctx = None
    deadline = rec["t0"] + BOX_BUDGET
    try:
        check_budget(deadline)
        ctx = connect_box(rec["email"], env)
        if ctx is None:
            raise RuntimeError("нет сервисного приложения — IMAP недоступен")
        ctx["deadline"] = deadline
        base = parse_iso(rec["recv_iso"]) if rec["recv_iso"] else anchor_dt
        since, before = imap_range_for(base)
        # INBOX не требует LIST; не сканируем список папок до первого поиска.
        order = []
        unresolved = False
        for inst in live_instances(rec):
            name = inst["folder"]
            if name in FOLDER_TYPE_MAP.values():
                order.append(name)
            else:
                unresolved = True
        if not rec["instances"]:
            name = rec.get("folder") or "INBOX"
            if name in FOLDER_TYPE_MAP.values():
                order.append(name)
            else:
                rec["folders"] = imap_op(ctx, list_folders)
                order.append(match_audit_folder(name, rec["folders"]) or "INBOX")
        if unresolved:
            try:
                rec["folders"] = imap_op(ctx, list_folders)
                for inst in live_instances(rec):
                    raw = match_audit_folder(inst["folder"], rec["folders"])
                    order.append(raw or "INBOX")
            except Exception as e:
                rec["incomplete"].add(("LIST", str(e)))
                order.append("INBOX")
        for raw in dict.fromkeys(order):
            check_folder(ctx, rec, raw, msgid, since, before, subject, sender_email, yes, dry_run)
        if len(rec["hits"]) < max(len(live_instances(rec)), 1):
            log("  Письмо не найдено/не все экземпляры найдены — остальные папки", pr=False)
            if not rec["folders"]:
                rec["folders"] = imap_op(ctx, list_folders)
            for raw, noselect in rec["folders"]:
                if noselect or raw in order or raw in rec["checked"]:
                    continue
                check_folder(ctx, rec, raw, msgid, since, before, subject, sender_email, yes, dry_run)
                if len(rec["hits"]) >= max(len(live_instances(rec)), 1):
                    break
    except Exception as e:
        if isinstance(e, TimeoutError) and "бюджет" in str(e):
            rec["incomplete"].add(("IMAP", str(e)))
        else:
            rec["imap_err"] = str(e) or type(e).__name__
            rec["incomplete"].add(("IMAP", rec["imap_err"]))
        log("  ! IMAP: %s" % e, pr=False)
    finally:
        if ctx is not None:
            disconnect(ctx.get("conn"))
    if not defer_audit and needs_audit(rec):
        resolve_box(rec, org, audit_token, env, msgid, sender_email, subject, anchor_dt, yes, dry_run)
    return finish_box(rec)


def resolve_box(rec, org, audit_token, env, msgid, sender_email, subject, anchor_dt, yes, dry_run):
    """Расширенный аудит только после IMAP. Один адресный проход с новым
    бюджетом, только по новым папкам; не повторяем неизвестное удаление."""
    try:
        extended_audit(rec, org, audit_token, msgid, anchor_dt)
    except Exception as e:
        rec["audit_incomplete"] = True
        log("  Не удалось полностью проверить аудит: %s" % e)
        return
    if not live_instances(rec) or any(h["res"] in (R_DEL_UNKNOWN, R_DEL_ERR) for h in rec["hits"]):
        return
    if len(rec["hits"]) >= len(live_instances(rec)):
        return
    attempted = rec.get("attempted", set()) | rec["checked"]
    names = {i["folder"] for i in live_instances(rec) if i["folder"]}
    if not names:
        return
    ctx = None
    try:
        # Не подключаемся заново только ради той же папки, если это уже известно.
        known = [match_audit_folder(name, rec["folders"]) for name in names]
        if all(raw and raw in attempted for raw in known):
            return
        ctx = connect_box(rec["email"], env)
        if ctx is None:
            return
        ctx["deadline"] = time.time() + BOX_BUDGET
        if not rec["folders"]:
            rec["folders"] = imap_op(ctx, list_folders)
        base = parse_iso(rec["recv_iso"]) if rec["recv_iso"] else anchor_dt
        since, before = imap_range_for(base)
        for name in sorted(names):
            raw = match_audit_folder(name, rec["folders"])
            if raw and raw not in attempted:
                log("  Адресный поиск по расширенному аудиту: %s" % name, pr=False)
                check_folder(ctx, rec, raw, msgid, since, before, subject, sender_email, yes, dry_run)
    except Exception as e:
        rec["incomplete"].add(("аудит-папка", str(e)))
        log("  ! адресная попытка: %s" % e, pr=False)
    finally:
        if ctx is not None:
            disconnect(ctx.get("conn"))


def finish_box(rec):
    """Не выдаём частичное удаление или частичный purge за полный успех."""
    sts = [h["res"] for h in rec["hits"]]
    alive = live_instances(rec)
    found = len(sts)
    if rec["instances"] and not alive and not found and not rec.get("audit_incomplete"):
        return R_PURGED
    if rec.get("imap_err"):
        sts.append(R_IMAP_ERR if not found else R_INCOMPLETE)
    if rec["incomplete"] or rec.get("audit_incomplete"):
        sts.append(R_INCOMPLETE)
    if found < len(alive):
        sts.append(R_NOT_FOUND)
    if not sts:
        sts.append(R_NOT_FOUND)
    return next(s for s in PRIORITY if s in sts)


def imap_stage(recs, org, audit_token, env, msgid, sender_email, subject, anchor_dt,
               yes, dry_run):
    """Сначала быстрый IMAP по всем, затем расширенный аудит проблемных."""
    deferred = {a.strip().lower() for a in env.get("Y360_RECALL_DEFER_EMAILS", "").split(",") if a.strip()}
    internal = [r for r in recs.values() if not r.get("external") and not r.get("skip")]
    internal.sort(key=lambda r: r["email"].lower() in deferred)
    log("Этап 4–5. IMAP: папки из аудита, затем остальные при необходимости")
    for rec in internal:
        log("Ящик %s: поиск" % rec["email"])
        log("  Папка аудита: %s" % (rec["folder"] or "INBOX (предположение)"), pr=False)
        rec["result"] = process_box(rec, org, audit_token, env, msgid, sender_email,
                                    subject, anchor_dt, yes, dry_run, defer_audit=True)
        rec["elapsed"] = time.time() - rec["t0"]
        if needs_audit(rec):
            checked = len(rec["checked"])
            attempted = len(rec.get("attempted", ()))
            if rec["incomplete"] or rec.get("imap_err"):
                detail = "Проверено папок: %d, попыток: %d; поиск неполный" % (checked, attempted)
            elif not rec["hits"]:
                detail = "Проверено папок: %d; письмо в проверенном диапазоне не найдено" % checked
            else:
                detail = "Проверено папок: %d; найдены не все известные экземпляры" % checked
            log("  %s. Проведу диагностику по журналу аудита (%.1f с)." % (detail, rec["elapsed"]))
        else:
            log("  %s (%.1f с)" % (rec["result"], rec["elapsed"]))
    pending = [r for r in internal if needs_audit(r)]
    if pending:
        log("Этап 6. Расширенный аудит: %d ящиков" % len(pending))
    for rec in pending:
        t = time.time()
        log("Расширенный аудит: %s" % rec["email"])
        resolve_box(rec, org, audit_token, env, msgid, sender_email, subject, anchor_dt,
                    yes, dry_run)
        rec["result"] = finish_box(rec)
        rec["elapsed"] += time.time() - t
        log("Ящик %s: %s (%.1f с)" % (rec["email"], rec["result"], rec["elapsed"]))


# --------------------------------------------------------------- отчёты
def show_summary(recs, external, skipped, t0, stages, partial=False):
    """Итоговая таблица и счётчики (ТЗ 11); partial — промежуточный отчёт при
    аварийном завершении или Ctrl+C."""
    log("")
    log("ПРОМЕЖУТОЧНЫЙ ОТЧЁТ (аварийное завершение)" if partial else "ИТОГОВАЯ СТАТИСТИКА")
    rows = []
    for r in sorted(recs.values(), key=lambda r: r["email"]):
        aud = r["folder"] or ("INBOX (предположение)" if r["folder_guess"] else "—")
        if r["hits"]:
            actual = ", ".join(sorted({decode_mod_utf7(h["folder"]) for h in r["hits"]}))
        elif any(i["purged"] for i in r["instances"]):
            actual = "— (удалено по аудиту)"
        else:
            actual = "—"
        flags = [h["flags"] for h in r["hits"]]
        if flags and all("\\Seen" in f for f in flags):
            seen = "прочитано"
        elif flags and not any("\\Seen" in f for f in flags):
            seen = "не прочитано"
        elif flags:
            seen = "смешанно"
        elif r.get("seen_mids") and r.get("unseen_mids"):
            seen = "смешанно (по аудиту)"
        elif r.get("seen_mids"):
            seen = "прочитано (по аудиту)"
        elif r.get("unseen_mids"):
            seen = "не прочитано (по аудиту)"
        else:
            seen = "—"
        elapsed = r.get("elapsed")
        result = r["result"] or (finish_box(r) if r["hits"] else "Не обработан")
        if r.get("audit_incomplete"):
            result += "; аудит неполный"
        rows.append((r["email"], aud, actual, seen, result,
                     ("%.1f с" % elapsed) if elapsed is not None else "—"))
    rows.extend((em, "—", "—", "—", R_EXTERNAL, "—") for em in sorted(external))
    rows.extend((em, "—", "—", "—", R_SKIPPED, "—") for em in sorted(skipped))
    table(("Получатель", "Папка по аудиту", "Фактическая папка", "Прочтение", "Результат", "Время"), rows)
    found_inst = sum(len(r["hits"]) for r in recs.values())
    seen_cnt = sum(1 for r in recs.values() for h in r["hits"] if "\\Seen" in h["flags"])
    unseen_cnt = sum(1 for r in recs.values() for h in r["hits"] if "\\Seen" not in h["flags"])
    del_us = sum(1 for r in recs.values() for h in r["hits"] if h["res"] == R_DELETED)
    del_earlier = sum(len([i for i in r["instances"] if i["purged"]]) for r in recs.values())
    untracked = sum(max(0, len([i for i in r["instances"] if not i["purged"]]) - len(r["hits"]))
                    for r in recs.values())
    problem = sum(1 for r in recs.values()
                  if r["result"] in (R_INCOMPLETE, R_IMAP_ERR, R_DEL_ERR, R_DEL_UNKNOWN, R_NOT_FOUND))
    log("")
    log("Получатели: " + recipient_counts(recs, external, skipped))
    log("Экземпляры: найдено %d (прочитано %d, не прочитано %d); удалено скриптом %d; "
          "удалено ранее по аудиту %d; не отслежено по аудиту %d"
          % (found_inst, seen_cnt, unseen_cnt, del_us, del_earlier, untracked))
    log("Проблемных ящиков: %d" % problem)
    log("Запросов API: %d" % API_CALLS[0], pr=False)
    if stages:
        log("Время этапов: %s; общее время: %.1f с"
              % (", ".join("%s=%.1f с" % kv for kv in stages.items()), time.time() - t0), pr=False)
        log("Общее время: %.1f с" % (time.time() - t0))
    else:
        log("Общее время: %.1f с" % (time.time() - t0))
    log("Подробности: process_log.txt")


# --------------------------------------------------------------------- main
def find_anchor(org, token, sender_email, sender_uid, subject, t_start, t_end, yes):
    """Этап 2: якорное событие — внешний отправитель: message_receive,
    внутренний: mailbox_send. Фильтр по отправителю (точный email) и части темы;
    разные письма не склеиваются: дедуп только по точному Message-ID.
    Возвращает (anchor | None, groups: msgid -> [send/receive события])."""
    anchor_type = "mailbox_send" if sender_uid else "message_receive"
    log("Этап 2. Поиск письма за указанный период")
    log("Тип события: %s; %s — %s МСК" % (anchor_type, msk_str(iso_utc(t_start)), msk_str(iso_utc(t_end))), pr=False)
    q = {"types": (anchor_type,), "afterDate": iso_utc(t_start), "beforeDate": iso_utc(t_end)}
    if sender_uid:
        q["includeUids"] = (sender_uid,)
    events = audit_query(org, token, q, client_uids={sender_uid} if sender_uid else None, client_types={anchor_type})
    log("Аудит: %d событий (запросов API: %d)" % (len(events), API_CALLS[0]), pr=False)
    cands = [e for e in events
             if e.get("eventType") == anchor_type and _first_email(e.get("from")) == sender_email
             and (subject or "").lower() in (e.get("subject") or "").lower()]
    cands.sort(key=lambda x: x.get("date") or "")
    if not cands:
        log("Совпадений в аудит-логе за период нет.")
        return None, None
    groups = {}
    for e in cands:
        key = norm_mid(e.get("msgId")) or ("uniq:" + (e.get("uniqId") or str(id(e))))
        groups.setdefault(key, []).append(e)
    cands = [grp[0] for grp in groups.values()]
    for grp in groups.values():
        boxes = []
        if len(grp) > 1:
            for e in grp:
                em = (e.get("userLogin") or "").lower()
                if em and em not in boxes:
                    boxes.append(em)
        grp[0]["_recv_boxes"] = boxes
    return pick_anchor(cands, yes), groups


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--from", dest="from_q", help="отправитель: email@example.com")
    ap.add_argument("--start", help='время поиска От, МСК: "2026-12-18 15:22"')
    ap.add_argument("--end", help='время поиска До, МСК: "2026-12-18 15:24"')
    ap.add_argument("--subject", help="тема или её часть")
    ap.add_argument("--yes", action="store_true",
                    help="удалять без подтверждения (не обходит проверки)")
    ap.add_argument("--dry-run", dest="dry_run", action="store_true",
                    help="только показать, ничего не изменять (приоритет над --yes)")
    ap.add_argument("--probe-filters", dest="probe", action="store_true",
                    help="живая проверка серверных фильтров аудита (только чтение)")
    args = ap.parse_args(argv)
    t0 = time.time()
    API_CALLS[0] = 0
    env = load_env()
    global IMAP_HOST, IMAP_PORT
    IMAP_HOST = (env.get("IMAP_HOST") or IMAP_HOST).strip()
    try:
        IMAP_PORT = int(env.get("IMAP_PORT") or IMAP_PORT)
    except (TypeError, ValueError):
        pass
    org = (env.get("Y360_ORG") or "").strip()
    if not org.isascii() or not org.isdecimal() or int(org) <= 0:
        log("Укажите ID своей организации в Y360_ORG (.env).")
        return 1
    audit_token = (env.get("Y360_AUDIT_TOKEN") or "").strip()
    directory_token = (env.get("Y360_DIRECTORY_TOKEN") or "").strip() or audit_token
    app_id, app_secret = env.get("YANDEX_SERVICE_APP_ID") or "", env.get("YANDEX_SERVICE_APP_SECRET") or ""
    skip_emails = {a.strip().lower() for a in (env.get(ENV_SKIP) or "").split(",") if a.strip()}
    log("=" * 74, pr=False)
    log("y360_recall.py v%s — %s" % (VERSION, "проверка без удаления" if args.dry_run else "поиск и удаление"))
    if args.probe:
        if not audit_token:
            log("! нет Y360_AUDIT_TOKEN (.env) — проверка фильтров невозможна")
            return 1
        probe_filters(org, audit_token)
        return 0
    if skip_emails:
        log("Настроенные исключения (%s): %s" % (ENV_SKIP, ", ".join(sorted(skip_emails))), pr=False)
    ask_missing(args)
    if not EMAIL_RE.fullmatch(args.from_q.strip()) or not args.subject.strip():
        log("! Некорректный адрес отправителя или пустая тема")
        return 1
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
        log("! нет Y360_AUDIT_TOKEN (.env) — аудит-лог недоступен, работать не с чем")
        return 1
    if not app_id or not app_secret:
        log("! нет YANDEX_SERVICE_APP_ID/SECRET — IMAP-часть (этапы 4–6) недоступна: только аудит")
    recs, external, skipped, stages = {}, [], [], {}
    try:
        t1 = time.time()
        log("Этап 1. Каталог пользователей")
        dmap, dcanon = directory_map(org, directory_token)
        if dmap is None:
            log("Каталог недоступен или неполный. Проверьте права Y360_DIRECTORY_TOKEN "
                "или Y360_AUDIT_TOKEN на чтение каталога. Поиск остановлен.")
            return 1
        sender_email = args.from_q.strip().lower()
        sender_uid = dmap.get(sender_email)
        skip_uids = {dmap[a] for a in skip_emails if a in dmap}
        log("UID отправителя по каталогу: %s" % (sender_uid or "не найден"), pr=False)
        log("Отправитель %s %s" % (sender_email,
                                   ("внутренний")
                                   if sender_uid else "внешний"))
        stages["каталог"] = time.time() - t1
        t2 = time.time()
        anchor, groups = find_anchor(org, audit_token, sender_email, sender_uid,
                                     args.subject, t_start, t_end, args.yes)
        if not anchor:
            log("Письмо не выбрано — выхожу.")
            return 0
        msgid = norm_mid(anchor.get("msgId"))
        if not msgid:
            log("! У якорного письма нет Message-ID — остановка (без него поиск и "
                "удаление недостоверны)")
            return 1
        anchor_dt = parse_iso(anchor["date"])
        log("Message-ID: %s" % msgid, pr=False)
        stages["якорное событие"] = time.time() - t2
        t3 = time.time()
        log("Этап 3. Сбор получателей (окно ±3 мин)...")
        recs, external, skipped = collect_recipients(
            org, audit_token, anchor, groups, msgid, anchor_dt, sender_email,
            sender_uid, dmap, dcanon, skip_emails, skip_uids)
        if not recs:
            log("Внутренних получателей для обработки нет.")
            show_summary(recs, external, skipped, t0, stages)
            return 0
        log("Получателей: %d (дедуп по uid)" % len(recs), pr=False)
        prelim_table(recs, external, skipped, t3)
        stages["получатели"] = time.time() - t3
        t5 = time.time()
        imap_stage(recs, org, audit_token, env, msgid, sender_email, anchor.get("subject") or args.subject,
                   anchor_dt, args.yes, args.dry_run)
        stages["IMAP+аудит"] = time.time() - t5
        show_summary(recs, external, skipped, t0, stages)
        return 2 if any(r["result"] in (R_INCOMPLETE, R_IMAP_ERR, R_DEL_ERR, R_DEL_UNKNOWN, R_NOT_FOUND) for r in recs.values()) else 0
    except KeyboardInterrupt:
        print()
        log("! Прервано пользователем (Ctrl+C) — сохраняю промежуточный отчёт")
        show_summary(recs, external, skipped, t0, stages, partial=True)
        return 130
    except Exception:
        import traceback
        log("! Необработанная ошибка:")
        log(traceback.format_exc(), pr=False)
        show_summary(recs, external, skipped, t0, stages, partial=True)
        return 1
    finally:
        log("Общее время: %.1f с" % (time.time() - t0), pr=False)
        log("=" * 74, pr=False)


if __name__ == "__main__":
    sys.exit(main())
