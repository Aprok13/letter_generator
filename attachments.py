"""Модель и форматирование приложений к письму."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass
class Attachment:
    title: str
    text: str
    pages: str = ""

    def list_line(self, index: int) -> str:
        line = f"{index}. {self.title.strip()}"
        pages = self.pages.strip()
        if not pages:
            return line
        if pages.endswith("л.") or pages.endswith("л"):
            return f"{line} на {pages}"
        return f"{line} на {pages} л."


def format_attachments_list(attachments: list[Attachment]) -> str:
    """Перечень приложений для тела письма (до подписи)."""
    if not attachments:
        return ""

    lines = ["Приложение:"]
    for i, att in enumerate(attachments, start=1):
        lines.append(att.list_line(i))
    return "\n".join(lines)


def attachment_heading(index: int, total: int) -> str:
    if total == 1:
        return "Приложение"
    return f"Приложение {index}"
