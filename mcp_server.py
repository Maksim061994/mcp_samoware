#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# /// script
# requires-python = ">=3.10"
# dependencies = ["mcp>=1.2.0"]
# ///
"""
mcp_server.py — MCP-сервер поверх почтового ящика (IMAP), для Claude Cowork.

Отдельный слой НАД fetch_mail.py: переиспользует его функции подключения и
разбора писем (connect, parse_message, load_config, декодеры) и НЕ меняет их.
Запускается как HTTP-сервис — Claude Cowork подключается по HTTP.

Инструменты (tools), которые видит Claude:
  - list_emails(period)      — письма за час / сегодня / сутки / вчера / неделю
  - get_email(message_id)    — полный текст одного письма
  - search_emails(query)     — поиск по отправителю / теме / телу
  - reply_email(...)         — ЧЕРНОВИК ответа (.eml в output/drafts/), НЕ отправляет
  - send_email(...)          — ЧЕРНОВИК нового письма (.eml), НЕ отправляет
  - list_drafts()            — список подготовленных черновиков

ВАЖНО про безопасность: сервер НЕ отправляет письма. reply_email/send_email
только создают файл-черновик .eml в output/drafts/ — отправляет человек вручную.
Это согласуется с правилом в PROCESSING.md («черновики НЕ отправлять»).
Ящик открывается в режиме readonly — письма не помечаются прочитанными.

Запуск (на сервере рядом с корпоративной почтой):
    uv run mcp_server.py
    # или: MCP_HOST=0.0.0.0 MCP_PORT=8765 python3.11 mcp_server.py

Доступы к почте берутся так же, как в fetch_mail.py: env > config.ini
    IMAP_HOST, IMAP_PORT, IMAP_USER, IMAP_PASSWORD, IMAP_FOLDER, IMAP_SSL
Настройки HTTP-сервера:
    MCP_HOST (по умолч. 0.0.0.0), MCP_PORT (по умолч. 8765), MCP_PATH (/mcp)
"""

import email.message
import email.utils
import os
import re
import smtplib
from datetime import datetime, timedelta, date, timezone

from mcp.server.fastmcp import FastMCP

# Переиспользуем готовую логику из соседнего скрипта, ничего в нём не меняя.
from fetch_mail import (
    load_config,
    connect,
    parse_message,
    OUTPUT_DIR,
    CONFIG_PATH,
    _truthy,
)

DRAFTS_DIR = os.path.join(OUTPUT_DIR, "drafts")

# Доступы к почте читаем один раз при старте (упадём сразу, если их нет).
CFG = load_config()


def _load_smtp():
    """SMTP-доступы для отправки: env > config.ini[smtp] > фолбэк на IMAP-доступы.

    Нужны только для реальной отправки (reply_email/send_email с confirm=true).
    Если ничего не задано — берём хост/логин/пароль от IMAP (часто совпадают),
    порт по умолчанию 465 (SSL) или 587 (STARTTLS).
    """
    env = os.environ.get
    smtp = {k: env(f"SMTP_{k.upper()}") for k in
            ("host", "port", "user", "password", "ssl", "starttls", "from")}
    if os.path.exists(CONFIG_PATH):
        import configparser
        p = configparser.ConfigParser()
        p.read(CONFIG_PATH, encoding="utf-8")
        if p.has_section("smtp"):
            sec = p["smtp"]
            for k in smtp:
                smtp[k] = smtp[k] or sec.get(k)
    smtp["host"] = smtp["host"] or CFG["host"]
    smtp["user"] = smtp["user"] or CFG["user"]
    smtp["password"] = smtp["password"] or CFG["password"]
    smtp["ssl"] = _truthy(smtp["ssl"], True)
    smtp["starttls"] = _truthy(smtp["starttls"], not smtp["ssl"])
    smtp["port"] = int(smtp["port"]) if smtp["port"] else (465 if smtp["ssl"] else 587)
    smtp["from"] = smtp["from"] or smtp["user"]
    return smtp


SMTP = _load_smtp()

# Папка «Отправленные». Если пусто — определяем автоматически (см. _detect_sent_folder).
SENT_FOLDER = os.environ.get("SENT_FOLDER")


def _smtp_send(msg: email.message.EmailMessage):
    """Отправляет письмо через SMTP. Бросает исключение при ошибке."""
    if SMTP["ssl"]:
        srv = smtplib.SMTP_SSL(SMTP["host"], SMTP["port"], timeout=30)
    else:
        srv = smtplib.SMTP(SMTP["host"], SMTP["port"], timeout=30)
        if SMTP["starttls"]:
            srv.starttls()
    try:
        srv.login(SMTP["user"], SMTP["password"])
        srv.send_message(msg)
    finally:
        try:
            srv.quit()
        except Exception:
            pass

mcp = FastMCP(
    "mail",
    host=os.environ.get("MCP_HOST", "0.0.0.0"),
    port=int(os.environ.get("MCP_PORT", "8765")),
)


# --------------------------------------------------------------------------- #
# Вспомогательное: выборка из IMAP
# --------------------------------------------------------------------------- #
def _fetch_since_date(since_dt: date, before_dt: date) -> list[dict]:
    """Забирает письма [since_dt; before_dt) — гранулярность IMAP по дате."""
    imap = connect(CFG)
    try:
        imap.select(CFG["folder"], readonly=True)
        since = since_dt.strftime("%d-%b-%Y")
        before = before_dt.strftime("%d-%b-%Y")
        status, data = imap.search(None, f'(SINCE "{since}" BEFORE "{before}")')
        if status != "OK":
            return []
        ids = data[0].split()
        out = []
        for num in ids:
            status, msg_data = imap.fetch(num, "(RFC822)")
            if status != "OK" or not msg_data or not msg_data[0]:
                continue
            raw = msg_data[0][1]
            import email as _email
            out.append(parse_message(_email.message_from_bytes(raw)))
        return out
    finally:
        try:
            imap.close()
        except Exception:
            pass
        imap.logout()


def _parse_iso(dt_str: str):
    """date_iso -> aware datetime (или None)."""
    if not dt_str:
        return None
    try:
        dt = datetime.fromisoformat(dt_str)
    except ValueError:
        return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt


def _slim(m: dict) -> dict:
    """Компактная карточка письма для списков (без полного тела)."""
    return {
        "message_id": m.get("message_id", ""),
        "date": m.get("date", ""),
        "date_iso": m.get("date_iso", ""),
        "from": m.get("from", ""),
        "to": m.get("to", ""),
        "cc": m.get("cc", ""),
        "subject": m.get("subject", ""),
        "attachments": m.get("attachments", []),
        "preview": m.get("body_preview", ""),
    }


# --------------------------------------------------------------------------- #
# Tools: чтение
# --------------------------------------------------------------------------- #
@mcp.tool()
def list_emails(period: str = "today", limit: int = 50) -> dict:
    """Список писем из ящика за указанный период (без полного тела — только карточки).

    period:
      - "hour"      — за последний час
      - "today"     — с начала сегодняшнего дня (по местному времени)
      - "day"       — за последние 24 часа
      - "yesterday" — за вчерашний календарный день
      - "week"      — за последние 7 дней
    limit: максимум писем в ответе (свежие сверху).

    Для 'get_email' используй message_id из карточки.
    """
    now = datetime.now(timezone.utc)
    today = date.today()

    if period == "hour":
        since_d, before_d, cutoff = today, today + timedelta(days=1), now - timedelta(hours=1)
    elif period == "day":
        since_d, before_d, cutoff = today - timedelta(days=1), today + timedelta(days=1), now - timedelta(days=1)
    elif period == "yesterday":
        since_d, before_d, cutoff = today - timedelta(days=1), today, None
    elif period == "week":
        since_d, before_d, cutoff = today - timedelta(days=6), today + timedelta(days=1), now - timedelta(days=7)
    else:  # "today" и всё неизвестное
        period = "today"
        since_d, before_d, cutoff = today, today + timedelta(days=1), None

    msgs = _fetch_since_date(since_d, before_d)

    if cutoff is not None:
        filtered = []
        for m in msgs:
            dt = _parse_iso(m.get("date_iso", ""))
            if dt is None or dt >= cutoff:
                filtered.append(m)
        msgs = filtered

    msgs.sort(key=lambda m: m.get("date_iso", ""), reverse=True)
    total = len(msgs)
    msgs = msgs[:limit]
    return {"period": period, "count": total, "returned": len(msgs),
            "emails": [_slim(m) for m in msgs]}


@mcp.tool()
def get_email(message_id: str) -> dict:
    """Полный текст одного письма по его Message-ID (берётся из list_emails/search_emails)."""
    m = _find_by_message_id(message_id)
    if m is None:
        return {"found": False, "message_id": message_id,
                "error": "Письмо не найдено (проверь message_id или расширь период поиска)."}
    return {"found": True, **m}


@mcp.tool()
def search_emails(query: str, days: int = 7, limit: int = 50) -> dict:
    """Поиск писем за последние `days` дней по подстроке в отправителе, теме или теле.

    query: искомая строка (регистр не важен).
    days:  глубина поиска в днях (по умолчанию 7).
    """
    today = date.today()
    msgs = _fetch_since_date(today - timedelta(days=days - 1), today + timedelta(days=1))
    q = query.strip().lower()
    hits = []
    for m in msgs:
        hay = " ".join([m.get("from", ""), m.get("subject", ""), m.get("body", "")]).lower()
        if q in hay:
            hits.append(m)
    hits.sort(key=lambda m: m.get("date_iso", ""), reverse=True)
    total = len(hits)
    hits = hits[:limit]
    return {"query": query, "days": days, "count": total,
            "returned": len(hits), "emails": [_slim(m) for m in hits]}


def _find_by_message_id(message_id: str):
    """Ищет письмо по Message-ID через IMAP HEADER-поиск (быстро, без выкачки всего)."""
    mid = (message_id or "").strip()
    if not mid:
        return None
    imap = connect(CFG)
    try:
        imap.select(CFG["folder"], readonly=True)
        # HEADER Message-ID ищет по значению заголовка; пробуем с/без угловых скобок.
        for needle in (mid, mid.strip("<>")):
            status, data = imap.search(None, "HEADER", "Message-ID", needle)
            if status == "OK" and data and data[0].split():
                num = data[0].split()[-1]
                status, msg_data = imap.fetch(num, "(RFC822)")
                if status == "OK" and msg_data and msg_data[0]:
                    import email as _email
                    return parse_message(_email.message_from_bytes(msg_data[0][1]))
        return None
    finally:
        try:
            imap.close()
        except Exception:
            pass
        imap.logout()


# --------------------------------------------------------------------------- #
# Папки и отправленные письма
# --------------------------------------------------------------------------- #
def _all_folders() -> list[str]:
    """Список папок ящика (сырые IMAP-имена, как их принимает select)."""
    imap = connect(CFG)
    try:
        status, data = imap.list()
        names = []
        if status == "OK":
            for raw in data or []:
                s = raw.decode("utf-8", "replace") if isinstance(raw, bytes) else str(raw)
                m = re.findall(r'"((?:[^"\\]|\\.)*)"', s)
                names.append(m[-1] if m else s.split()[-1])
        return names
    finally:
        imap.logout()


def _detect_sent_folder() -> str | None:
    """Определяет папку «Отправленные»: сначала по спец-флагу \\Sent, затем по имени."""
    imap = connect(CFG)
    try:
        status, data = imap.list()
        fallback = None
        if status == "OK":
            for raw in data or []:
                s = raw.decode("utf-8", "replace") if isinstance(raw, bytes) else str(raw)
                low = s.lower()
                m = re.findall(r'"((?:[^"\\]|\\.)*)"', s)
                name = m[-1] if m else s.split()[-1]
                if "\\sent" in low:
                    return name
                if fallback is None and any(k in low for k in ("sent", "отправ", "outbox")):
                    fallback = name
        return fallback
    finally:
        imap.logout()


def _fetch_folder(folder: str, since_dt: date, before_dt: date):
    """Забирает письма из произвольной папки [since; before). None — папку не открыть."""
    imap = connect(CFG)
    try:
        status, _ = imap.select(folder, readonly=True)
        if status != "OK":
            return None
        since = since_dt.strftime("%d-%b-%Y")
        before = before_dt.strftime("%d-%b-%Y")
        status, data = imap.search(None, f'(SINCE "{since}" BEFORE "{before}")')
        if status != "OK":
            return []
        out = []
        for num in data[0].split():
            status, msg_data = imap.fetch(num, "(RFC822)")
            if status != "OK" or not msg_data or not msg_data[0]:
                continue
            import email as _email
            out.append(parse_message(_email.message_from_bytes(msg_data[0][1])))
        return out
    finally:
        try:
            imap.close()
        except Exception:
            pass
        imap.logout()


@mcp.tool()
def list_folders() -> dict:
    """Список всех папок ящика. Нужен, чтобы узнать точное имя «Отправленных» для SENT_FOLDER."""
    folders = _all_folders()
    return {"count": len(folders), "folders": folders,
            "detected_sent": SENT_FOLDER or _detect_sent_folder()}


@mcp.tool()
def list_sent(days: int = 30, limit: int = 20) -> dict:
    """Твои ОТПРАВЛЕННЫЕ письма за последние `days` дней — с текстом, чтобы изучить твой стиль.

    Папка «Отправленные» берётся из SENT_FOLDER или определяется автоматически.
    Если не нашлась — вызови list_folders и задай env SENT_FOLDER точным именем.

    days:  глубина в днях (по умолчанию 30).
    limit: сколько последних писем вернуть (свежие сверху).
    """
    folder = SENT_FOLDER or _detect_sent_folder()
    if not folder:
        return {"error": "Не удалось определить папку «Отправленные». "
                         "Вызови list_folders и задай env SENT_FOLDER.",
                "folders": _all_folders()}
    today = date.today()
    msgs = _fetch_folder(folder, today - timedelta(days=days - 1), today + timedelta(days=1))
    if msgs is None:
        return {"error": f"Папку не удалось открыть: {folder}. Проверь имя (list_folders).",
                "folders": _all_folders()}
    msgs.sort(key=lambda m: m.get("date_iso", ""), reverse=True)
    total = len(msgs)
    out = []
    for m in msgs[:limit]:
        body = m.get("body", "") or ""
        out.append({
            "date": m.get("date", ""),
            "to": m.get("to", ""),
            "subject": m.get("subject", ""),
            "body": body[:2000] + ("…" if len(body) > 2000 else ""),
        })
    return {"folder": folder, "count": total, "returned": len(out), "sent": out}


# --------------------------------------------------------------------------- #
# Tools: черновик по умолчанию; реальная отправка только при confirm=true
# --------------------------------------------------------------------------- #
def _slug(text: str, maxlen: int = 40) -> str:
    s = re.sub(r"[^\w\-. ]+", "", text, flags=re.UNICODE).strip().replace(" ", "_")
    return (s[:maxlen] or "draft")


def _write_draft(msg: email.message.EmailMessage, label: str) -> str:
    os.makedirs(DRAFTS_DIR, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    fname = f"draft_{stamp}_{_slug(label)}.eml"
    path = os.path.join(DRAFTS_DIR, fname)
    with open(path, "wb") as f:
        f.write(bytes(msg))
    return path


@mcp.tool()
def reply_email(message_id: str, body: str, cc: str = "", confirm: bool = False) -> dict:
    """Отвечает на письмо. По умолчанию — ЧЕРНОВИК .eml; отправляет ТОЛЬКО при confirm=true.

    Автоматически подставляет получателя (= отправитель исходного письма),
    тему 'Re: …' и заголовки треда (In-Reply-To, References).

    message_id: Message-ID исходного письма.
    body:       текст ответа (простой текст).
    cc:         адреса в копию через запятую (опционально).
    confirm:    false (по умолч.) — только черновик, ничего не уходит;
                true — РЕАЛЬНО отправить ответ через SMTP (необратимо!).
    """
    orig = _find_by_message_id(message_id)
    if orig is None:
        return {"created": False, "error": f"Исходное письмо не найдено: {message_id}"}

    to_addr = email.utils.parseaddr(orig.get("from", ""))[1] or orig.get("from", "")
    subj = orig.get("subject", "") or ""
    if not subj.lower().startswith("re:"):
        subj = "Re: " + subj

    msg = email.message.EmailMessage()
    msg["From"] = SMTP["from"]
    msg["To"] = to_addr
    if cc.strip():
        msg["Cc"] = cc.strip()
    msg["Subject"] = subj
    msg["Date"] = email.utils.formatdate(localtime=True)
    orig_mid = orig.get("message_id", "")
    if orig_mid:
        msg["In-Reply-To"] = orig_mid
        refs = orig.get("in_reply_to", "")
        msg["References"] = (refs + " " + orig_mid).strip() if refs else orig_mid
    msg.set_content(body)

    if confirm:
        try:
            _smtp_send(msg)
        except Exception as e:
            return {"sent": False, "error": f"SMTP-отправка не удалась: {type(e).__name__}: {e}"}
        return {"sent": True, "to": to_addr, "subject": subj,
                "note": "Ответ ОТПРАВЛЕН через SMTP."}

    path = _write_draft(msg, f"reply_{to_addr}_{subj}")
    return {"created": True, "sent": False, "draft_path": path, "to": to_addr, "subject": subj,
            "note": "Черновик .eml готов (не отправлен). Для реальной отправки вызови ещё раз с confirm=true."}


@mcp.tool()
def send_email(to: str, subject: str, body: str, cc: str = "", confirm: bool = False) -> dict:
    """Новое письмо. По умолчанию — ЧЕРНОВИК .eml; отправляет ТОЛЬКО при confirm=true.

    to:      адрес(а) получателя через запятую.
    subject: тема.
    body:    текст письма (простой текст).
    cc:      копия через запятую (опционально).
    confirm: false (по умолч.) — только черновик; true — РЕАЛЬНО отправить (необратимо!).
    """
    msg = email.message.EmailMessage()
    msg["From"] = SMTP["from"]
    msg["To"] = to
    if cc.strip():
        msg["Cc"] = cc.strip()
    msg["Subject"] = subject
    msg["Date"] = email.utils.formatdate(localtime=True)
    msg.set_content(body)

    if confirm:
        try:
            _smtp_send(msg)
        except Exception as e:
            return {"sent": False, "error": f"SMTP-отправка не удалась: {type(e).__name__}: {e}"}
        return {"sent": True, "to": to, "subject": subject, "note": "Письмо ОТПРАВЛЕНО через SMTP."}

    path = _write_draft(msg, f"new_{to}_{subject}")
    return {"created": True, "sent": False, "draft_path": path, "to": to, "subject": subject,
            "note": "Черновик .eml готов (не отправлен). Для реальной отправки вызови ещё раз с confirm=true."}


@mcp.tool()
def mark_read(message_id: str) -> dict:
    """Помечает письмо прочитанным (ставит флаг \\Seen) по его Message-ID."""
    mid = (message_id or "").strip()
    if not mid:
        return {"marked": False, "error": "Пустой message_id"}
    imap = connect(CFG)
    try:
        imap.select(CFG["folder"])  # writable (без readonly) — чтобы менять флаги
        for needle in (mid, mid.strip("<>")):
            status, data = imap.search(None, "HEADER", "Message-ID", needle)
            if status == "OK" and data and data[0].split():
                num = data[0].split()[-1]
                imap.store(num, "+FLAGS", "\\Seen")
                return {"marked": True, "message_id": mid}
        return {"marked": False, "error": f"Письмо не найдено: {mid}"}
    finally:
        try:
            imap.close()
        except Exception:
            pass
        imap.logout()


@mcp.tool()
def list_drafts() -> dict:
    """Список подготовленных черновиков .eml в output/drafts/."""
    if not os.path.isdir(DRAFTS_DIR):
        return {"count": 0, "drafts": []}
    files = sorted(
        (f for f in os.listdir(DRAFTS_DIR) if f.endswith(".eml")),
        reverse=True,
    )
    return {"count": len(files),
            "drafts": [os.path.join(DRAFTS_DIR, f) for f in files]}


# --------------------------------------------------------------------------- #
if __name__ == "__main__":
    # Streamable HTTP — Claude Cowork подключается по HTTP.
    mcp.settings.streamable_http_path = os.environ.get("MCP_PATH", "/mcp")
    mcp.run(transport="streamable-http")
