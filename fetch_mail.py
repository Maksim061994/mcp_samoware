#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
fetch_mail.py — сбор писем за вчерашний день по IMAP.

Что делает:
  1. Подключается к IMAP-серверу (доступы берутся из config.ini или переменных
     окружения — НЕ хранятся в коде).
  2. Забирает письма за вчерашний день (по дате получения).
  3. Корректно декодирует заголовки и тело (в т.ч. кириллицу, MIME, base64/qp).
  4. Складывает результат в два файла в папке output/:
        - mail_YYYY-MM-DD.json  (машиночитаемый — для слоя обработки)
        - mail_YYYY-MM-DD.md    (человекочитаемый — быстро проглядеть)

Запуск:
    python3 fetch_mail.py                 # за вчера
    python3 fetch_mail.py --date 2026-07-06   # за конкретную дату
    python3 fetch_mail.py --days 3        # за последние 3 дня

Доступы (приоритет: env > config.ini):
    IMAP_HOST, IMAP_PORT, IMAP_USER, IMAP_PASSWORD, IMAP_FOLDER, IMAP_SSL
"""

import argparse
import configparser
import email
import email.header
import email.utils
import imaplib
import json
import os
import re
import sys
from datetime import datetime, timedelta, date

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "config.ini")
OUTPUT_DIR = os.path.join(HERE, "output")


# --------------------------------------------------------------------------- #
# Конфигурация
# --------------------------------------------------------------------------- #
def load_config():
    """Читает доступы из env, затем из config.ini. Env имеет приоритет."""
    cfg = {
        "host": os.environ.get("IMAP_HOST"),
        "port": os.environ.get("IMAP_PORT"),
        "user": os.environ.get("IMAP_USER"),
        "password": os.environ.get("IMAP_PASSWORD"),
        "folder": os.environ.get("IMAP_FOLDER"),
        "ssl": os.environ.get("IMAP_SSL"),
    }
    if os.path.exists(CONFIG_PATH):
        parser = configparser.ConfigParser()
        parser.read(CONFIG_PATH, encoding="utf-8")
        if parser.has_section("imap"):
            sec = parser["imap"]
            cfg["host"] = cfg["host"] or sec.get("host")
            cfg["port"] = cfg["port"] or sec.get("port")
            cfg["user"] = cfg["user"] or sec.get("user")
            cfg["password"] = cfg["password"] or sec.get("password")
            cfg["folder"] = cfg["folder"] or sec.get("folder")
            cfg["ssl"] = cfg["ssl"] if cfg["ssl"] is not None else sec.get("ssl")

    cfg["port"] = int(cfg["port"]) if cfg["port"] else (993 if _truthy(cfg["ssl"], True) else 143)
    cfg["folder"] = cfg["folder"] or "INBOX"
    cfg["ssl"] = _truthy(cfg["ssl"], True)

    missing = [k for k in ("host", "user", "password") if not cfg[k]]
    if missing:
        sys.exit(
            "Не заданы доступы к почте: " + ", ".join(missing) +
            ".\nЗаполни config.ini (см. config.example.ini) или задай переменные окружения."
        )
    return cfg


def _truthy(val, default=False):
    if val is None:
        return default
    return str(val).strip().lower() in ("1", "true", "yes", "on", "да")


# --------------------------------------------------------------------------- #
# Декодирование
# --------------------------------------------------------------------------- #
def decode_mime_words(raw):
    """Декодирует MIME-заголовок (Subject/From/...) в обычную строку."""
    if raw is None:
        return ""
    parts = email.header.decode_header(raw)
    out = []
    for text, enc in parts:
        if isinstance(text, bytes):
            try:
                out.append(text.decode(enc or "utf-8", errors="replace"))
            except (LookupError, TypeError):
                out.append(text.decode("utf-8", errors="replace"))
        else:
            out.append(text)
    return "".join(out).strip()


def get_body(msg):
    """Возвращает текстовое тело письма (предпочитает text/plain)."""
    plain, html = "", ""
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = str(part.get("Content-Disposition") or "")
            if "attachment" in disp.lower():
                continue
            if ctype == "text/plain":
                plain += _decode_part(part)
            elif ctype == "text/html":
                html += _decode_part(part)
    else:
        ctype = msg.get_content_type()
        if ctype == "text/plain":
            plain = _decode_part(msg)
        elif ctype == "text/html":
            html = _decode_part(msg)

    body = plain if plain.strip() else _strip_html(html)
    return body.strip()


def _decode_part(part):
    payload = part.get_payload(decode=True)
    if payload is None:
        return ""
    charset = part.get_content_charset() or "utf-8"
    try:
        return payload.decode(charset, errors="replace")
    except (LookupError, TypeError):
        return payload.decode("utf-8", errors="replace")


def _strip_html(html):
    if not html:
        return ""
    text = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", html)
    text = re.sub(r"(?s)<br\s*/?>", "\n", text)
    text = re.sub(r"(?s)</p>", "\n", text)
    text = re.sub(r"(?s)<[^>]+>", " ", text)
    text = re.sub(r"&nbsp;", " ", text)
    text = re.sub(r"&amp;", "&", text)
    text = re.sub(r"&lt;", "<", text)
    text = re.sub(r"&gt;", ">", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n\s*\n\s*\n+", "\n\n", text)
    return text


def get_attachments(msg):
    names = []
    if msg.is_multipart():
        for part in msg.walk():
            disp = str(part.get("Content-Disposition") or "")
            if "attachment" in disp.lower():
                fn = part.get_filename()
                names.append(decode_mime_words(fn) if fn else "(без имени)")
    return names


# --------------------------------------------------------------------------- #
# Выборка по IMAP
# --------------------------------------------------------------------------- #
def connect(cfg):
    try:
        if cfg["ssl"]:
            imap = imaplib.IMAP4_SSL(cfg["host"], cfg["port"])
        else:
            imap = imaplib.IMAP4(cfg["host"], cfg["port"])
    except imaplib.IMAP4.abort as e:
        msg = str(e)
        if "ESMTP" in msg or "SMTP" in msg:
            sys.exit(
                f"Похоже, порт {cfg['port']} — это SMTP (сервер ответил: {msg}).\n"
                "Нужен IMAP-порт: укажи в config.ini port = 993, ssl = true "
                "(или port = 143, ssl = false)."
            )
        sys.exit(f"Не удалось подключиться к IMAP: {msg}")
    try:
        imap.login(cfg["user"], cfg["password"])
    except imaplib.IMAP4.error as e:
        sys.exit(f"Ошибка авторизации (проверь логин/пароль; при 2FA нужен пароль приложения): {e}")
    return imap


def fetch_range(cfg, since_date, before_date):
    """Забирает письма с since_date (вкл.) до before_date (искл.)."""
    imap = connect(cfg)
    try:
        imap.select(cfg["folder"], readonly=True)  # readonly: письма не помечаются прочитанными
        since = since_date.strftime("%d-%b-%Y")
        before = before_date.strftime("%d-%b-%Y")
        status, data = imap.search(None, f'(SINCE "{since}" BEFORE "{before}")')
        if status != "OK":
            sys.exit(f"IMAP search вернул статус {status}")
        ids = data[0].split()
        messages = []
        for num in ids:
            status, msg_data = imap.fetch(num, "(RFC822)")
            if status != "OK" or not msg_data or not msg_data[0]:
                continue
            raw = msg_data[0][1]
            msg = email.message_from_bytes(raw)
            messages.append(parse_message(msg))
        return messages
    finally:
        try:
            imap.close()
        except Exception:
            pass
        imap.logout()


def parse_message(msg):
    date_hdr = msg.get("Date", "")
    dt = email.utils.parsedate_to_datetime(date_hdr) if date_hdr else None
    body = get_body(msg)
    return {
        "date": date_hdr,
        "date_iso": dt.isoformat() if dt else "",
        "from": decode_mime_words(msg.get("From", "")),
        "to": decode_mime_words(msg.get("To", "")),
        "cc": decode_mime_words(msg.get("Cc", "")),
        "subject": decode_mime_words(msg.get("Subject", "")),
        "message_id": (msg.get("Message-ID", "") or "").strip(),
        "in_reply_to": (msg.get("In-Reply-To", "") or "").strip(),
        "attachments": get_attachments(msg),
        "body": body,
        "body_preview": (body[:500] + "…") if len(body) > 500 else body,
    }


# --------------------------------------------------------------------------- #
# Вывод
# --------------------------------------------------------------------------- #
def write_outputs(messages, tag):
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    json_path = os.path.join(OUTPUT_DIR, f"mail_{tag}.json")
    md_path = os.path.join(OUTPUT_DIR, f"mail_{tag}.md")

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(
            {"generated_at": datetime.now().isoformat(), "count": len(messages), "messages": messages},
            f, ensure_ascii=False, indent=2,
        )

    lines = [f"# Письма за {tag}", "", f"Всего писем: **{len(messages)}**", ""]
    for i, m in enumerate(messages, 1):
        lines.append(f"## {i}. {m['subject'] or '(без темы)'}")
        lines.append(f"- **От:** {m['from']}")
        lines.append(f"- **Кому:** {m['to']}")
        if m["cc"]:
            lines.append(f"- **Копия:** {m['cc']}")
        lines.append(f"- **Дата:** {m['date']}")
        if m["attachments"]:
            lines.append(f"- **Вложения:** {', '.join(m['attachments'])}")
        lines.append("")
        lines.append("```")
        lines.append(m["body_preview"] or "(пустое тело)")
        lines.append("```")
        lines.append("")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))

    return json_path, md_path


# --------------------------------------------------------------------------- #
# main
# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="Сбор писем за вчера (или заданный период) по IMAP.")
    ap.add_argument("--date", help="Конкретная дата YYYY-MM-DD (по умолчанию — вчера).")
    ap.add_argument("--days", type=int, help="За последние N дней (перекрывает --date).")
    args = ap.parse_args()

    cfg = load_config()

    if args.days:
        before = date.today() + timedelta(days=1)
        since = date.today() - timedelta(days=args.days - 1)
        tag = f"{since.isoformat()}_{(before - timedelta(days=1)).isoformat()}"
    elif args.date:
        since = datetime.strptime(args.date, "%Y-%m-%d").date()
        before = since + timedelta(days=1)
        tag = since.isoformat()
    else:
        since = date.today() - timedelta(days=1)
        before = date.today()
        tag = since.isoformat()

    print(f"Забираю письма: SINCE {since} BEFORE {before} (папка {cfg['folder']})…")
    messages = fetch_range(cfg, since, before)
    json_path, md_path = write_outputs(messages, tag)
    print(f"Готово. Писем: {len(messages)}")
    print(f"  JSON: {json_path}")
    print(f"  MD:   {md_path}")


if __name__ == "__main__":
    main()
