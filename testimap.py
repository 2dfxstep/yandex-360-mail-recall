#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""testimap v2.5 — диагностический IMAP-инструмент для ящиков Яндекс 360.

Только чтение: НИКАКИЕ письма не изменяются, не удаляются, не выталкиваются.
Проверяет арсенал, которым пользуется y360_recall.py (v2.5):

  1) CAPABILITY      — список возможностей сервера (UIDPLUS и др.)
  2) NOOP            — живость соединения
  3) LIST            — список папок (доступные и \\Noselect отдельно)
  4) STATUS          — MESSAGES / UNSEEN / UIDNEXT / UIDVALIDITY папки
  5) EXAMINE         — чтение папки без записи
  6) SEARCH ON <дата> SUBJECT <тема>  — метод 1 (литерал UTF-8)
  7) SEARCH ON <дата>                 — метод 2 по одному дню
  8) SEARCH SINCE+BEFORE              — метод 2 с окном
  9) FETCH 100 последних              — заголовки (UID FLAGS INTERNALDATE HEADER.FIELDS)

Запрещённые по ТЗ способы (SEARCH ALL/TEXT/FROM/HEADER, TEXT-поиск,
загрузка полных писем) не используются.

Пример:
  python testimap.py --env .env --email a@example.com --subject "Тестовое письмо" \
      --date 2026-12-01 --folder INBOX

Результат: таблица (проверка | статус | длительность | счётчик | детали) и
общий итог. Статусы: Успешно / Отказ сервера / Некорректная команда / Таймаут / Обрыв связи / Ошибка.
Обрыв соединения (EOF, ConnectionResetError, timeout) не прерывает диагностику:
следующая проверка выполняется по новому соединению. Логи без секретов.
"""
import argparse
import json
import os
import ssl
import sys
import time
from datetime import datetime, timedelta

try:
    import imaplib
except ImportError:
    print("testimap: модуль imaplib недоступен", file=sys.stderr)
    sys.exit(2)

try:
    import y360_recall as Y
except ImportError:
    print("testimap: положи файл в одну папку с y360_recall.py", file=sys.stderr)
    sys.exit(2)

VERSION = Y.VERSION
IMAP_HOST = "imap.yandex.com"
IMAP_PORT = 993
SOCKET_TIMEOUT = 30

OK, NO, BAD, TIMEOUT, EOF, EXC = ("Успешно", "Отказ сервера", "Некорректная команда", "Таймаут", "Обрыв связи", "Ошибка")


def load_env(path):
    env = {}
    if not path or not os.path.exists(path):
        return env
    with open(path, encoding="utf-8") as fh:
        for line in fh:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, _, v = line.partition("=")
            env[k.strip()] = v.strip().strip('"').strip("'")
    return env


def connect(email_addr, token, env):
    if token is None:
        token = Y.service_token(env.get("YANDEX_SERVICE_APP_ID"),
                                env.get("YANDEX_SERVICE_APP_SECRET"), email_addr)
    return Y.imap_connect(email_addr, token, timeout=SOCKET_TIMEOUT)


def classify(e):
    """(статус, короткое описание) для исключения диагностики."""
    s = "%s: %s" % (type(e).__name__, str(e))
    low = s.lower()
    if "timed out" in low:
        return TIMEOUT, s
    if isinstance(e, (imaplib.IMAP4.abort, ConnectionError, OSError, ssl.SSLError)):
        return EOF, s
    if isinstance(e, imaplib.IMAP4.error):
        txt = str(e).strip().upper()
        if txt.startswith("NO"):
            return NO, s
        if txt.startswith("BAD"):
            return BAD, s
        return EXC, s
    return EXC, s


def run_check(fn, conn, *a):
    """Прогон одной проверки: (статус, секунды, счётчик, детали)."""
    t0 = time.time()
    try:
        count, detail = fn(conn, *a)
    except (imaplib.IMAP4.abort, ConnectionError, OSError, ssl.SSLError) as e:
        st, s = classify(e)
        return st, time.time() - t0, "", s + " (обрыв — соединение будет пересоздано)"
    except imaplib.IMAP4.error as e:
        st, s = classify(e)
        return st, time.time() - t0, "", s
    except Exception as e:
        st, s = classify(e)
        return st, time.time() - t0, "", s
    return OK, time.time() - t0, count, detail


# ------------------------------------------------------------ сами проверки
def chk_capability(conn):
    typ, data = conn.capability()
    if typ != "OK":
        raise imaplib.IMAP4.error("%s %r" % (typ, data))
    caps = b" ".join(c for c in data if isinstance(c, bytes))
    txt = caps.decode("ascii", "replace")
    key = [c for c in ("UIDPLUS", "IDLE", "MOVE", "UNSELECT") if c in txt]
    return "cap: %s" % (", ".join(key) or "—"), txt[:110]


def chk_noop(conn):
    typ, _ = conn.noop()
    if typ != "OK":
        raise imaplib.IMAP4.error("NOOP статус %s" % typ)
    return "живое соединение", ""


def chk_list(conn):
    folders = Y.list_folders(conn)
    sel = [f for f, ns in folders if not ns]
    names = ", ".join(Y.decode_mod_utf7(f) for f in sel[:10])
    extra = "" if len(sel) <= 10 else " …(+%d)" % (len(sel) - 10)
    return ("папок: %d (NoSelect: %d): %s%s"
            % (len(folders), len(folders) - len(sel), names, extra)), ""


def chk_status(conn, folder):
    typ, data = conn.status(Y.quote_folder(folder), "(MESSAGES UNSEEN UIDNEXT UIDVALIDITY)")
    if typ != "OK":
        raise imaplib.IMAP4.error("%s %r" % (typ, data))
    raw = (data[0] or b"").decode("ascii", "replace") if data else ""
    return "ответ STATUS", raw


def chk_examine(conn, folder):
    sel, err, uv, exists = Y.select_folder(conn, folder, readonly=True)
    if sel is None:
        raise imaplib.IMAP4.error("NO EXAMINE отклонён: %s" % err)
    return ("EXISTS=%s UIDVALIDITY=%s" % (exists, uv)), ""


def _search_once(conn, criteria_args, literal=None):
    conn.literal = literal
    try:
        typ, data = conn.uid("SEARCH", *criteria_args)
    finally:
        conn.literal = None
    if typ != "OK":
        raise imaplib.IMAP4.error("%s %r" % (typ, data))
    uids = (data[0] or b"").split()
    return "найдено %d UID" % len(uids), " ".join(u.decode() for u in uids[:8])[:110]


def chk_search_on_subject(conn, on, subject):
    if not subject:
        raise imaplib.IMAP4.error("нет --subject — проверка пропущена")
    return _search_once(conn, ("CHARSET", "UTF-8", "ON", on, "SUBJECT"),
                        literal=subject.encode("utf-8"))


def chk_search_on(conn, on):
    return _search_once(conn, ("ON", on))


def chk_search_since_before(conn, since, before):
    return _search_once(conn, ("SINCE", since, "BEFORE", before))


def chk_fetch_tail(conn, folder, count=100):
    """FETCH count последних по sequence-номерам (без SEARCH ALL)."""
    sel, err, uv, exists = Y.select_folder(conn, folder, readonly=True)
    if sel is None:
        raise imaplib.IMAP4.error("NO EXAMINE отклонён: %s" % err)
    if not exists:
        return "папка пуста", ""
    hi = int(exists)
    lo = max(1, hi - count + 1)
    t0 = time.time()
    typ, data = conn.fetch("%d:%d" % (lo, hi), Y.FETCH_SPEC)
    if typ != "OK":
        raise imaplib.IMAP4.error("%s %r" % (typ, data))
    items = Y.parse_fetch(data)
    partial = len({it["uid"] for it in items}) != hi-lo+1
    if partial:
        raise imaplib.IMAP4.error("NO неполный FETCH: %d/%d заголовков" % (len(items), hi-lo+1))
    mids = sum(1 for it in items if it.get("mid"))
    return ("прочитано %d/%d заголовков (MID: %d) за %.1f с%s"
            % (len(items), hi - lo + 1, mids, time.time() - t0,
               "; частично" if partial else "")), ""


# -------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(
        description="testimap v%s — IMAP-диагностика ящиков Яндекс 360 (только чтение)"
                    % VERSION)
    ap.add_argument("--env", default=".env", help="путь к .env (APP_ID/SECRET)")
    ap.add_argument("--email", required=True, help="email проверяемого ящика")
    ap.add_argument("--token", default=None,
                    help="готовый OAuth-токен ящика (иначе token-exchange из --env)")
    ap.add_argument("--folder", default="INBOX", help="папка для STATUS/EXAMINE/FETCH")
    ap.add_argument("--subject", default="Тестовое письмо",
                    help="тема для SEARCH ON+SUBJECT (литерал UTF-8)")
    ap.add_argument("--date", default=None,
                    help="дата проверок ON/SINCE+BEFORE (ГГГГ-ММ-ДД, по умолч. сегодня)")
    ap.add_argument("--tail", type=int, default=100, help="сколько последних для FETCH")
    ap.add_argument("--json", action="store_true", help="дополнительно JSON-вывод")
    args = ap.parse_args()

    env = {**load_env(args.env), **os.environ}
    if not env.get("YANDEX_SERVICE_APP_SECRET"):
        env["YANDEX_SERVICE_APP_SECRET"] = env.get("SECRET")
    Y.IMAP_HOST = env.get("IMAP_HOST") or IMAP_HOST
    Y.IMAP_PORT = int(env.get("IMAP_PORT") or IMAP_PORT)
    if not 1 <= args.tail <= 500:
        ap.error("--tail должен быть от 1 до 500")
    if not args.token and not (env.get("YANDEX_SERVICE_APP_ID") and
                               env.get("YANDEX_SERVICE_APP_SECRET")):
        print("testimap: в .env нет YANDEX_SERVICE_APP_ID/SECRET и не задан --token",
              file=sys.stderr)
        sys.exit(2)

    dt = args.date or datetime.now(Y.MSK).strftime("%Y-%m-%d")
    on = "%02d-%s-%04d" % (int(dt[8:10]), Y.MONTHS_ABBR[int(dt[5:7]) - 1],
                           int(dt[:4]))
    day_after = datetime(int(dt[:4]), int(dt[5:7]), int(dt[8:10])) + timedelta(days=1)
    before = "%02d-%s-%04d" % (day_after.day, Y.MONTHS_ABBR[day_after.month - 1],
                               day_after.year)

    print("testimap v%s — %s, ящик %s, только чтение" % (VERSION, Y.IMAP_HOST,
                                                         args.email))
    print("=" * 78)
    rows = []
    conn, token = None, args.token
    ops = [
        ("CAPABILITY", lambda c: chk_capability(c)),
        ("NOOP", lambda c: chk_noop(c)),
        ("LIST", lambda c: chk_list(c)),
        ("STATUS %s" % args.folder, lambda c: chk_status(c, args.folder)),
        ("EXAMINE %s" % args.folder, lambda c: chk_examine(c, args.folder)),
        ("SEARCH ON %s SUBJECT" % on,
         lambda c: chk_search_on_subject(c, on, args.subject)),
        ("SEARCH ON %s" % on, lambda c: chk_search_on(c, on)),
        ("SEARCH SINCE %s BEFORE %s" % (on, before),
         lambda c: chk_search_since_before(c, on, before)),
        ("FETCH %d последних" % args.tail,
         lambda c: chk_fetch_tail(c, args.folder, args.tail)),
    ]
    need_reconnect = False
    selected = False
    for name, fn in ops:
        if need_reconnect or conn is None:
            t0 = time.time()
            try:
                Y.disconnect(conn)
                conn = connect(args.email, token, env)
                selected = False
                # Явный --token сохраняется при переподключении.
                need_reconnect = False
            except Exception as e:
                st, s = classify(e)
                rows.append({"check": "connect", "status": st,
                             "sec": round(time.time() - t0, 1), "count": "",
                             "detail": s})
                print("Соединение не восстановлено — диагностика остановлена.")
                break
        if name.startswith("SEARCH") and not selected:
            st, sec, count, detail = run_check(chk_examine, conn, args.folder)
            rows.append({"check": "EXAMINE (перед повторным SEARCH)", "status": st, "sec": round(sec, 1), "count": count, "detail": detail})
            if st != OK:
                need_reconnect = st in (EOF, TIMEOUT)
                continue
            selected = True
        st, sec, count, detail = run_check(fn, conn)
        if name.startswith("EXAMINE"):
            selected = st == OK
        if st in (EOF, TIMEOUT):
            need_reconnect = True
        rows.append({"check": name, "status": st, "sec": round(sec, 1),
                     "count": count, "detail": detail})

    Y.disconnect(conn)
    if rows:
        w = max(len(r["check"]) for r in rows)
        for r in rows:
            print("%-*s | %-20s | %6.1f с | %-24s | %s"
                  % (w, r["check"], r["status"], r["sec"], r["count"],
                     r["detail"] if isinstance(r["detail"], str) else ""))
        stats = {}
        for r in rows:
            stats[r["status"]] = stats.get(r["status"], 0) + 1
        print("-" * 78)
        print("Итог: %s" % ", ".join("%s=%d" % kv for kv in sorted(stats.items())))
        if stats.get(OK, 0) == len(rows):
            print("Все проверки пройдены.")
        elif stats.get(OK, 0) == 0:
            print("Ни одна проверка не прошла: проверьте токен/доступ или сеть.")
    if args.json:
        print(json.dumps(rows, ensure_ascii=False, indent=2))
    return 0 if rows and all(r["status"] == OK for r in rows) else 2


if __name__ == "__main__":
    sys.exit(main())
