"""Письма Альфа-Банка с выписками: скачать ZIP-вложения в архив.

Ящик открываем только на чтение — письма остаются непрочитанными.
Каждое вложение скачиваем один раз (реестр по Message-ID + имени файла).
"""
from __future__ import annotations

import email
import imaplib
import json
import re
from collections.abc import Callable
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from email.utils import parsedate_to_datetime
from pathlib import Path

from cvetopt.core.settings import EnvSettings, StatementsConfig
from cvetopt.mail.attachments import _decode_mime_header, _imap_connect

_IMAP_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
# «Выписка за период с 2026-12-01 по 2026-12-01»
_PERIOD_RX = re.compile(r"с\s+(\d{4}-\d{2}-\d{2})\s+по\s+(\d{4}-\d{2}-\d{2})")


@dataclass
class FetchedAttachment:
    path: Path
    subject: str
    received: datetime | None
    period: tuple[date, date] | None


def _imap_date(d: date) -> str:
    return f"{d.day:02d}-{_IMAP_MONTHS[d.month - 1]}-{d.year}"


def _registry_path(inbox: Path) -> Path:
    return inbox / "_registry.json"


def _load_registry(inbox: Path) -> set[str]:
    try:
        return set(json.loads(_registry_path(inbox).read_text(encoding="utf-8")))
    except (OSError, ValueError):
        return set()


def _save_registry(inbox: Path, keys: set[str]) -> None:
    p = _registry_path(inbox)
    tmp = p.with_suffix(".tmp")
    tmp.write_text(json.dumps(sorted(keys), ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(p)


def period_from_subject(subject: str) -> tuple[date, date] | None:
    m = _PERIOD_RX.search(subject)
    if not m:
        return None
    return date.fromisoformat(m.group(1)), date.fromisoformat(m.group(2))


def fetch_statement_attachments(env: EnvSettings, cfg: StatementsConfig, inbox: Path,
                                log: Callable[[str], None], lookback_days: int | None = None
                                ) -> list[FetchedAttachment]:
    """Новые вложения писем банка за lookback_days → inbox/<дата письма>_<имя>."""
    if not env.mail_email or not env.mail_password:
        raise RuntimeError("Почта: в .env не заданы MAIL_EMAIL / MAIL_PASSWORD")
    yaml_mail = env.yaml_config().mail
    host = env.mail_imap_host or yaml_mail.imap_host
    inbox.mkdir(parents=True, exist_ok=True)
    seen = _load_registry(inbox)
    since = date.today() - timedelta(days=lookback_days or cfg.lookback_days)
    sender = next((s for s in cfg.from_contains if "@" in s), "")

    imap = _imap_connect(host, yaml_mail.imap_port, yaml_mail.use_ssl, log)
    out: list[FetchedAttachment] = []
    try:
        imap.login(env.mail_email, env.mail_password)
        status, _ = imap.select(yaml_mail.folder, readonly=True)
        if status != "OK":
            raise RuntimeError(f"Почта: не открылась папка {yaml_mail.folder}")
        criteria = f'(SINCE {_imap_date(since)}' + (f' FROM "{sender}")' if sender else ")")
        status, data = imap.search(None, criteria)
        ids = data[0].split() if status == "OK" and data and data[0] else []
        log(f"Выписки: писем от банка с {since:%d.%m.%Y} — {len(ids)}")
        for num in ids:
            status, data = imap.fetch(num, "(BODY.PEEK[])")
            if status != "OK" or not data or not isinstance(data[0], tuple):
                continue
            msg = email.message_from_bytes(data[0][1])
            frm = _decode_mime_header(msg.get("From")).lower()
            if cfg.from_contains and not any(s.lower() in frm for s in cfg.from_contains):
                continue
            subject = _decode_mime_header(msg.get("Subject"))
            if cfg.subject_contains and cfg.subject_contains.lower() not in subject.lower():
                continue
            try:
                received = parsedate_to_datetime(msg.get("Date")) if msg.get("Date") else None
            except (TypeError, ValueError):
                received = None
            msg_id = (msg.get("Message-ID") or f"{num.decode()}-{subject}").strip()
            for part in msg.walk():
                fname = part.get_filename()
                if not fname:
                    continue
                fname = Path(_decode_mime_header(fname)).name
                if not fname.lower().endswith((".zip", ".csv")):
                    continue
                key = f"{msg_id}|{fname}"
                if key in seen:
                    continue
                payload = part.get_payload(decode=True) or b""
                stamp = received.strftime("%Y-%m-%d_%H%M") if received else "nodate"
                path = inbox / f"{stamp}_{fname}"
                path.write_bytes(payload)
                seen.add(key)
                out.append(FetchedAttachment(path, subject, received, period_from_subject(subject)))
                log(f"Выписки: скачано «{fname}» ({subject})")
    finally:
        try:
            imap.logout()
        except (imaplib.IMAP4.error, OSError):
            pass
        _save_registry(inbox, seen)
    return out
