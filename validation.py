"""Валидация полей формы письма."""

from __future__ import annotations

from attachments import Attachment

# key -> человекочитаемое имя поля
REQUIRED_FIELDS: dict[str, str] = {
    "{LETTER_SUBJECT}": "Тема письма",
    "{LETTER_BODY}": "Текст письма",
    "{RECIPIENT_NAME}": "ФИО адресата",
    "{RECIPIENT_SALUTATION}": "Обращение к адресату",
    "{SENDER_NAME}": "ФИО отправителя",
}

RECOMMENDED_FIELDS: dict[str, str] = {
    "{LETTER_DATE}": "Дата письма",
    "{RECIPIENT_ROLE}": "Должность адресата",
    "{SENDER_ROLE}": "Должность отправителя",
}


def validate_form(
    replacements: dict[str, str],
    attachments: list[Attachment],
) -> tuple[list[str], list[str]]:
    """
    Возвращает (критические ошибки, предупреждения).
    Критические ошибки блокируют генерацию.
    """
    errors: list[str] = []
    warnings: list[str] = []

    for key, label in REQUIRED_FIELDS.items():
        if not replacements.get(key, "").strip():
            errors.append(label)

    for key, label in RECOMMENDED_FIELDS.items():
        if not replacements.get(key, "").strip():
            warnings.append(label)

    for i, att in enumerate(attachments, start=1):
        if not att.title.strip():
            errors.append(f"Приложение {i}: не указан заголовок")
        if not att.text.strip():
            warnings.append(f"Приложение {i}: пустой текст")

    return errors, warnings
