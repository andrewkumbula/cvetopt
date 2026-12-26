"""Накладная (HAWB) списания за перелёт: гипсофила ли это.

На странице баланса у обоих списаний недели один номер AWB, но ссылка у каждой строки ведёт
на свой PDF. В нём текстом: «NOTIFY B-GYP.LATIN» и строка груза «FRESH CUT FLOWERS2 24 25»
(места, вес, оплачиваемый вес — он же «Вес» на балансе).
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from urllib.parse import urljoin

from playwright.async_api import Page

from cvetopt.core.settings import BalanceAutoGypsophilaConfig

_CARGO_LINE = re.compile(r"FLOWERS\s*(\d+)\s+([\d.,]+)\s+([\d.,]+)", re.I)


@dataclass(frozen=True)
class GypsophilaVerdict:
    is_gypsophila: bool = False
    problem: str = ""


def pdf_text(body: bytes) -> str:
    # Здесь, а не вверху файла: без библиотеки программа должна запускаться.
    from pypdf import PdfReader

    return "\n".join(page.extract_text() or "" for page in PdfReader(io.BytesIO(body)).pages)


def classify_awb_text(text: str, weight: float, marker: str) -> GypsophilaVerdict:
    flat = re.sub(r"\s+", "", text).upper()
    if not flat:
        return GypsophilaVerdict(problem="в PDF нет текста (скан)")
    if re.sub(r"\s+", "", marker).upper() not in flat:
        return GypsophilaVerdict()
    cargo = _CARGO_LINE.search(text)
    if cargo is None:
        return GypsophilaVerdict(problem="метка есть, но вес в накладной не найден")
    pdf_weight = float(cargo[3].replace(",", "."))
    if abs(pdf_weight - weight) > 0.5:
        return GypsophilaVerdict(problem=f"метка есть, но вес в накладной {pdf_weight:g}")
    return GypsophilaVerdict(is_gypsophila=True)


async def check_gypsophila(
    page: Page, href: str | None, weight: float, cfg: BalanceAutoGypsophilaConfig
) -> GypsophilaVerdict:
    """Не бросает: одна нечитаемая накладная не должна останавливать прогон."""
    if not href:
        return GypsophilaVerdict(problem="в строке нет ссылки на накладную")
    try:
        # request делит cookies со страницей; страница баланса остаётся открытой.
        resp = await page.context.request.get(urljoin(page.url, href), timeout=cfg.pdf_timeout_ms)
        body = await resp.body()
        if not resp.ok or not body.startswith(b"%PDF"):
            return GypsophilaVerdict(problem=f"накладная не скачалась (HTTP {resp.status})")
        return classify_awb_text(pdf_text(body), weight, cfg.marker)
    except Exception as e:
        return GypsophilaVerdict(problem=f"накладная не прочиталась ({type(e).__name__})")
