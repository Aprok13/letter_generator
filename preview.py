"""Текстовый предпросмотр письма."""

from __future__ import annotations

from attachments import Attachment, attachment_heading, format_attachments_list


def build_preview(replacements: dict[str, str], attachments: list[Attachment]) -> str:
    """Формирует текст предпросмотра по текущим данным формы."""
    r = replacements
    lines: list[str] = []
    lines.append("═" * 42)
    lines.append(
        f"Почтовый адресс {r.get('{MAIL_ADRESS}', '')}"
    )
    lines.append("═" * 42)
    lines.append("  РЕКВИЗИТЫ")
    lines.append("═" * 42)
    lines.append(
        f"От {r.get('{LETTER_DATE}', '')} № {r.get('{OUTGOING_NUM}', '')}"
    )
    lines.append(
        f"На № {r.get('{INCOMING_NUM}', '')} от {r.get('{INCOMING_DATE}', '')}"
    )
    lines.append("")

    lines.append("─" * 42)
    lines.append("  ПОЛУЧАТЕЛЬ")
    lines.append("─" * 42)
    lines.append(r.get("{RECIPIENT_ROLE}", ""))
    lines.append(r.get("{RECIPIENT_ORG}", ""))
    lines.append(r.get("{RECIPIENT_NAME}", ""))
    lines.append("")

    lines.append("─" * 42)
    lines.append("  ОТПРАВИТЕЛЬ")
    lines.append("─" * 42)
    lines.append(f"{r.get('{SENDER_ROLE}', '')}  |  {r.get('{SENDER_NAME}', '')}")
    lines.append("")

    lines.append("═" * 42)
    lines.append("  ТЕКСТ ПИСЬМА")
    lines.append("═" * 42)
    subject = r.get("{LETTER_SUBJECT}", "").strip() or "«не указана»"
    lines.append(f"\n{subject}\n")
    salutation = r.get("{RECIPIENT_SALUTATION}", "").strip() or "…"
    lines.append(f"Уважаемый {salutation},")
    lines.append("")
    body = r.get("{LETTER_BODY}", "").strip() or "«текст не указан»"
    lines.append(body)
    lines.append("")

    attach_list = format_attachments_list(attachments)
    if attach_list:
        lines.append(attach_list)
        lines.append("")

    signature = r.get("{SIGNATURE_LINE}", "").strip()
    if signature:
        lines.append(signature)
    lines.append("")

    if attachments:
        lines.append("═" * 42)
        lines.append("  СТРАНИЦЫ ПРИЛОЖЕНИЙ")
        lines.append("═" * 42)
        total = len(attachments)
        for index, att in enumerate(attachments, start=1):
            lines.append("")
            lines.append(f"{'─' * 20} {attachment_heading(index, total):>20}")
            lines.append(f"{'':>22}{att.title.strip()}")
            lines.append("")
            text = att.text.strip() or "«текст не указан»"
            lines.append(text)
            if index < total:
                lines.append("\n" + "·" * 42 + "\n")

    return "\n".join(lines)
