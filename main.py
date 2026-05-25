"""Десктоп-приложение (Tkinter) для генерации писем DOCX."""

from __future__ import annotations

import os
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from attachments import Attachment
from docx_engine import generate_letter
from preview import build_preview
from theme import COLORS, FONTS, bind_mousewheel, setup_theme, style_listbox, style_text_widget
from validation import REQUIRED_FIELDS, validate_form

APP_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = APP_DIR / "templates" / "Шаблон.docx"
OUTPUT_DIR = APP_DIR / "output"

FIELD_GROUPS: list[tuple[str, list[tuple[str, str, str, bool]]]] = [
    (
        "Реквизиты письма",
        [
            ("{LETTER_DATE}", "Дата", date.today().strftime("%d.%m.%Y"), False),
            ("{OUTGOING_NUM}", "Исходящий №", "____", False),
            ("{INCOMING_NUM}", "Входящий №", "____", False),
            ("{INCOMING_DATE}", "Дата входящего", "_________", False),
            ("{MAIL_ADRESS}", "Эл. почта", "_________", True),
        ],
    ),
    (
        "Получатель",
        [
            ("{RECIPIENT_ROLE}", "Должность", "Старосте", False),
            ("{RECIPIENT_ORG}", "Организация", 'ООО "Станкин"', False),
            ("{RECIPIENT_NAME}", "ФИО", "Петрову Петру Викторовичу", True),
            ("{RECIPIENT_SALUTATION}", "Обращение", "Петру Петру Викторовичу", True),
        ],
    ),
    (
        "Отправитель",
        [
            ("{SENDER_ROLE}", "Должность", "Студент", False),
            ("{SENDER_NAME}", "ФИО", "Иванов Роман Валерьевич", True),
        ],
    ),
    (
        "Текст письма",
        [
            ("{LETTER_SUBJECT}", "Тема письма", "О лабораторных работах", True),
            ("{LETTER_BODY}", "Текст письма", "Прошу принять лабораторные работы.", True),
            ("{SIGNATURE_LINE}", "Подпись", "Подпись_______________", True),
        ],
    ),
]


class AttachmentDialog(tk.Toplevel):
    def __init__(
        self,
        parent: LetterGeneratorApp,
        attachment: Attachment | None = None,
        title: str = "Приложение",
    ) -> None:
        super().__init__(parent)
        self.title(title)
        self.geometry("640x520")
        self.resizable(True, True)
        self.configure(bg=COLORS["bg"])
        self.result: Attachment | None = None

        self.title_var = tk.StringVar(value=attachment.title if attachment else "")
        self.pages_var = tk.StringVar(value=attachment.pages if attachment else "")

        outer = ttk.Frame(self, style="Card.TFrame", padding=20)
        outer.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        ttk.Label(outer, text=title, style="Section.TLabel").grid(
            row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 12)
        )

        ttk.Label(outer, text="Заголовок *", style="Card.TLabel").grid(row=1, column=0, sticky=tk.W)
        ttk.Entry(outer, textvariable=self.title_var, width=42).grid(
            row=1, column=1, sticky=tk.EW, pady=6
        )

        ttk.Label(outer, text="Кол-во листов", style="Card.TLabel").grid(row=2, column=0, sticky=tk.W)
        ttk.Entry(outer, textvariable=self.pages_var, width=12).grid(
            row=2, column=1, sticky=tk.W, pady=6
        )

        ttk.Label(outer, text="Текст", style="Card.TLabel").grid(row=3, column=0, sticky=tk.NW)
        self.text_widget = tk.Text(outer, height=10, width=42, wrap=tk.WORD)
        style_text_widget(self.text_widget, multiline=True)
        self.text_widget.grid(row=3, column=1, sticky=tk.NSEW, pady=6)
        if attachment:
            self.text_widget.insert("1.0", attachment.text)

        btn_row = ttk.Frame(outer, style="Card.TFrame")
        btn_row.grid(row=4, column=0, columnspan=2, pady=(14, 0), sticky=tk.E)
        ttk.Button(btn_row, text="Сохранить", style="Primary.TButton", command=self._save).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(btn_row, text="Отмена", command=self.destroy).pack(side=tk.LEFT)

        outer.columnconfigure(1, weight=1)
        outer.rowconfigure(3, weight=1)
        self.transient(parent)
        self.grab_set()

    def _save(self) -> None:
        title = self.title_var.get().strip()
        if not title:
            messagebox.showwarning("Проверка", "Укажите заголовок приложения.", parent=self)
            return
        self.result = Attachment(
            title=title,
            text=self.text_widget.get("1.0", tk.END).strip(),
            pages=self.pages_var.get().strip(),
        )
        self.destroy()


class LetterGeneratorApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Генератор писем DOCX")
        self.geometry("1440x1100")
        self.minsize(960, 640)

        setup_theme(self)

        self.entries: dict[str, tk.StringVar] = {}
        self.field_widgets: dict[str, tk.Widget] = {}
        self.body_text: tk.Text | None = None
        self.form_canvas: tk.Canvas | None = None
        self.output_path_var = tk.StringVar()
        self.attachments: list[Attachment] = []
        self.status_var = tk.StringVar(
            value="Заполните форму — предпросмотр обновляется автоматически"
        )
        self._preview_job: str | None = None

        self._build_ui()
        self._bind_preview_updates()
        self._update_preview()
        self._check_template()

    def _check_template(self) -> None:
        if not TEMPLATE_PATH.is_file():
            messagebox.showerror(
                "Шаблон не найден",
                f"Файл шаблона отсутствует:\n{TEMPLATE_PATH}",
            )

    def _build_header(self) -> None:
        header = ttk.Frame(self, style="Header.TFrame", padding=(24, 18))
        header.pack(fill=tk.X)

        text_col = ttk.Frame(header, style="Header.TFrame")
        text_col.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ttk.Label(text_col, text="Генератор писем", style="HeaderTitle.TLabel").pack(anchor=tk.W)
        ttk.Label(
            text_col,
            text="Официальные письма DOCX · шаблон · приложения · предпросмотр",
            style="HeaderSub.TLabel",
        ).pack(anchor=tk.W, pady=(4, 0))

        badge = tk.Label(
            header,
            text=" DOCX ",
            font=("Segoe UI", 9, "bold"),
            bg=COLORS["accent"],
            fg="white",
            padx=8,
            pady=4,
        )
        badge.pack(side=tk.RIGHT, padx=(12, 0))

    def _build_ui(self) -> None:
        self._build_header()

        content = ttk.Frame(self, padding=(16, 12))
        content.pack(fill=tk.BOTH, expand=True)

        main_pane = ttk.Panedwindow(content, orient=tk.HORIZONTAL)
        main_pane.pack(fill=tk.BOTH, expand=True)

        left_card = self._make_card(main_pane)
        right_card = self._make_card(main_pane, preview=True)
        main_pane.add(left_card, weight=3)
        main_pane.add(right_card, weight=2)

        self._build_form_panel(left_card)
        self._build_preview_panel(right_card)
        self._build_footer()

    def _make_card(self, parent: ttk.Panedwindow, *, preview: bool = False) -> ttk.Frame:
        wrapper = ttk.Frame(parent, style="Card.TFrame", padding=2)
        inner = tk.Frame(
            wrapper,
            bg=COLORS["preview_header"] if preview else COLORS["surface"],
            highlightbackground=COLORS["border"],
            highlightthickness=1,
        )
        inner.pack(fill=tk.BOTH, expand=True, padx=1, pady=1)
        wrapper._inner = inner  # type: ignore[attr-defined]
        return wrapper

    @staticmethod
    def _card_inner(card: ttk.Frame) -> tk.Frame:
        return card._inner  # type: ignore[attr-defined]

    def _build_form_panel(self, card: ttk.Frame) -> None:
        parent = self._card_inner(card)
        parent.configure(bg=COLORS["surface"])

        head = ttk.Frame(parent, style="Card.TFrame", padding=(16, 14, 16, 8))
        head.pack(fill=tk.X)
        ttk.Label(head, text="Данные документа", style="Section.TLabel").pack(anchor=tk.W)
        ttk.Label(
            head,
            text="Поля со звёздочкой (*) обязательны для генерации",
            style="CardMuted.TLabel",
        ).pack(anchor=tk.W, pady=(4, 0))

        canvas_wrap = ttk.Frame(parent, style="Card.TFrame", padding=(12, 0, 12, 12))
        canvas_wrap.pack(fill=tk.BOTH, expand=True)

        self.form_canvas = tk.Canvas(
            canvas_wrap,
            highlightthickness=0,
            bg=COLORS["surface"],
            bd=0,
        )
        scrollbar = ttk.Scrollbar(canvas_wrap, orient=tk.VERTICAL, command=self.form_canvas.yview)
        scroll_frame = ttk.Frame(self.form_canvas, style="Card.TFrame")

        scroll_frame.bind(
            "<Configure>",
            lambda e: self.form_canvas.configure(scrollregion=self.form_canvas.bbox("all")),
        )
        self.form_canvas.create_window((0, 0), window=scroll_frame, anchor=tk.NW, width=500)
        self.form_canvas.configure(yscrollcommand=scrollbar.set)

        self.form_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        bind_mousewheel(self.form_canvas, scroll_frame)

        row = 0
        for group_title, fields in FIELD_GROUPS:
            lf = ttk.LabelFrame(scroll_frame, text=f"  {group_title}  ", padding=12)
            lf.grid(row=row, column=0, sticky=tk.EW, pady=(0, 12))
            row += 1

            for r, (key, label, default, required) in enumerate(fields):
                lbl_style = "Card.TLabel"
                lbl_text = label + ("  *" if required else "")
                if required:
                    lbl = tk.Label(
                        lf,
                        text=lbl_text,
                        font=FONTS["label_req"],
                        fg=COLORS["primary"],
                        bg=COLORS["surface"],
                        anchor=tk.W,
                    )
                else:
                    lbl = ttk.Label(lf, text=lbl_text, style=lbl_style)
                lbl.grid(row=r, column=0, sticky=tk.NW, padx=(0, 10), pady=5)

                if key == "{LETTER_BODY}":
                    var = tk.StringVar(value=default)
                    self.entries[key] = var
                    text = tk.Text(lf, height=4, width=40, wrap=tk.WORD)
                    style_text_widget(text, multiline=True)
                    text.insert("1.0", default)
                    text.grid(row=r, column=1, sticky=tk.EW, pady=5)
                    self.body_text = text
                    self.field_widgets[key] = text
                    text.bind("<<Modified>>", self._on_body_modified)
                else:
                    var = tk.StringVar(value=default)
                    self.entries[key] = var
                    entry = ttk.Entry(lf, textvariable=var, width=42)
                    entry.grid(row=r, column=1, sticky=tk.EW, pady=5)
                    self.field_widgets[key] = entry

                lf.columnconfigure(1, weight=1)

        attach_lf = ttk.LabelFrame(scroll_frame, text="  Приложения  ", padding=12)
        attach_lf.grid(row=row, column=0, sticky=tk.EW, pady=(0, 4))

        ttk.Label(
            attach_lf,
            text="Перечень — в теле письма, полный текст — в конце документа",
            style="CardMuted.TLabel",
            wraplength=460,
        ).pack(anchor=tk.W, pady=(0, 8))

        list_frame = ttk.Frame(attach_lf, style="Card.TFrame")
        list_frame.pack(fill=tk.BOTH, expand=True)

        self.attachments_listbox = tk.Listbox(list_frame, height=5)
        style_listbox(self.attachments_listbox)
        lb_scroll = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.attachments_listbox.yview)
        self.attachments_listbox.configure(yscrollcommand=lb_scroll.set)
        self.attachments_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lb_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        btn_frame = ttk.Frame(attach_lf, style="Card.TFrame")
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        for text, cmd, style in [
            ("+ Добавить", self._add_attachment, "Accent.TButton"),
            ("Изменить", self._edit_attachment, "TButton"),
            ("Удалить", self._remove_attachment, "TButton"),
        ]:
            ttk.Button(btn_frame, text=text, command=cmd, style=style).pack(
                side=tk.LEFT, padx=(0, 8)
            )

        self.attachments_listbox.bind("<Double-1>", lambda e: self._edit_attachment())
        scroll_frame.columnconfigure(0, weight=1)

    def _build_preview_panel(self, card: ttk.Frame) -> None:
        parent = self._card_inner(card)

        head = tk.Frame(parent, bg=COLORS["preview_header"], padx=16, pady=14)
        head.pack(fill=tk.X)
        tk.Label(
            head,
            text="Предпросмотр",
            font=FONTS["heading"],
            fg=COLORS["text"],
            bg=COLORS["preview_header"],
        ).pack(side=tk.LEFT)
        tk.Label(
            head,
            text="обновляется при вводе",
            font=FONTS["status"],
            fg=COLORS["text_muted"],
            bg=COLORS["preview_header"],
        ).pack(side=tk.LEFT, padx=(10, 0))

        preview_wrap = tk.Frame(
            parent,
            bg=COLORS["preview_border"],
            padx=1,
            pady=1,
        )
        preview_wrap.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 12))

        preview_inner = tk.Frame(preview_wrap, bg=COLORS["preview_bg"])
        preview_inner.pack(fill=tk.BOTH, expand=True)

        self.preview_text = tk.Text(preview_inner, wrap=tk.WORD)
        style_text_widget(self.preview_text, readonly=True)
        preview_scroll = ttk.Scrollbar(
            preview_inner, orient=tk.VERTICAL, command=self.preview_text.yview
        )
        self.preview_text.configure(yscrollcommand=preview_scroll.set)
        self.preview_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        preview_scroll.pack(side=tk.RIGHT, fill=tk.Y)

    def _build_footer(self) -> None:
        footer = ttk.Frame(self, style="Footer.TFrame", padding=(20, 14))
        footer.pack(fill=tk.X)

        status_frame = ttk.Frame(footer, style="Footer.TFrame")
        status_frame.pack(fill=tk.X, pady=(0, 10))

        self.status_dot = tk.Label(
            status_frame,
            text="●",
            font=("Segoe UI", 8),
            fg=COLORS["success"],
            bg=COLORS["footer"],
        )
        self.status_dot.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Label(status_frame, textvariable=self.status_var, style="Muted.TLabel").pack(
            side=tk.LEFT
        )

        path_row = ttk.Frame(footer, style="Footer.TFrame")
        path_row.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(path_row, text="Сохранить как:", style="Muted.TLabel").pack(side=tk.LEFT)
        ttk.Entry(path_row, textvariable=self.output_path_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True, padx=10
        )
        ttk.Button(path_row, text="Обзор…", command=self._browse_output).pack(side=tk.LEFT)

        btn_row = ttk.Frame(footer, style="Footer.TFrame")
        btn_row.pack(fill=tk.X)
        ttk.Button(
            btn_row,
            text="Сгенерировать DOCX",
            style="Primary.TButton",
            command=self._generate,
        ).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Button(btn_row, text="Проверить поля", style="Accent.TButton", command=self._run_validation).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        ttk.Button(btn_row, text="Папка output", command=self._open_output_dir).pack(side=tk.LEFT)

        self._set_default_output_path()

    def _on_body_modified(self, _event: tk.Event | None = None) -> None:
        if self.body_text:
            self.body_text.edit_modified(False)
        self._schedule_preview()

    def _bind_preview_updates(self) -> None:
        for var in self.entries.values():
            var.trace_add("write", lambda *_: self._schedule_preview())

    def _schedule_preview(self) -> None:
        if self._preview_job:
            self.after_cancel(self._preview_job)
        self._preview_job = self.after(200, self._update_preview)

    def _get_body_text(self) -> str:
        if self.body_text:
            return self.body_text.get("1.0", tk.END).strip()
        return self.entries.get("{LETTER_BODY}", tk.StringVar()).get().strip()

    def _collect_replacements(self) -> dict[str, str]:
        data = {key: var.get().strip() for key, var in self.entries.items()}
        data["{LETTER_BODY}"] = self._get_body_text()
        return data

    def _update_preview(self) -> None:
        self._preview_job = None
        text = build_preview(self._collect_replacements(), self.attachments)
        self.preview_text.configure(state=tk.NORMAL)
        self.preview_text.delete("1.0", tk.END)
        self.preview_text.insert("1.0", text)
        self.preview_text.configure(state=tk.DISABLED)

    def _set_field_bg(self, widget: tk.Widget, bg: str) -> None:
        highlight = COLORS["error_border"] if bg == COLORS["error_bg"] else COLORS["border"]
        if isinstance(widget, tk.Text):
            widget.configure(bg=bg, highlightbackground=highlight)
        else:
            try:
                widget.configure(background=bg)
            except tk.TclError:
                pass

    def _highlight_errors(self, error_labels: set[str]) -> None:
        for key, widget in self.field_widgets.items():
            label = REQUIRED_FIELDS.get(key, "")
            bg = COLORS["error_bg"] if label in error_labels else COLORS["surface"]
            self._set_field_bg(widget, bg)
        self.status_dot.configure(fg=COLORS["error_border"])

    def _clear_highlights(self) -> None:
        for widget in self.field_widgets.values():
            self._set_field_bg(widget, COLORS["surface"])
        self.status_dot.configure(fg=COLORS["success"])

    def _run_validation(self, show_ok: bool = True) -> bool:
        replacements = self._collect_replacements()
        errors, warnings = validate_form(replacements, self.attachments)

        self._clear_highlights()
        if errors:
            self._highlight_errors(set(errors))
            self.status_var.set("Заполните обязательные поля (*)")
            messagebox.showwarning(
                "Проверка данных",
                "Заполните обязательные поля:\n\n• " + "\n• ".join(errors),
            )
            return False

        if warnings:
            self.status_var.set("Есть рекомендации — можно продолжить")
            self.status_dot.configure(fg="#d97706")
            if show_ok:
                messagebox.showinfo(
                    "Рекомендации",
                    "Желательно заполнить:\n\n• " + "\n• ".join(warnings),
                )
        else:
            self.status_var.set("Все обязательные поля заполнены")
            self.status_dot.configure(fg=COLORS["success"])
            if show_ok:
                messagebox.showinfo("Проверка", "Обязательные поля заполнены корректно.")

        return True

    def _refresh_attachments_list(self) -> None:
        self.attachments_listbox.delete(0, tk.END)
        for i, att in enumerate(self.attachments, start=1):
            pages = f"  ·  {att.pages} л." if att.pages.strip() else ""
            self.attachments_listbox.insert(tk.END, f"  {i}.  {att.title}{pages}")
        self._schedule_preview()

    def _selected_attachment_index(self) -> int | None:
        selection = self.attachments_listbox.curselection()
        return int(selection[0]) if selection else None

    def _add_attachment(self) -> None:
        dialog = AttachmentDialog(self, title="Новое приложение")
        self.wait_window(dialog)
        if dialog.result:
            self.attachments.append(dialog.result)
            self._refresh_attachments_list()

    def _edit_attachment(self) -> None:
        index = self._selected_attachment_index()
        if index is None:
            messagebox.showinfo("Выбор", "Выберите приложение в списке.")
            return
        dialog = AttachmentDialog(
            self,
            attachment=self.attachments[index],
            title="Редактирование приложения",
        )
        self.wait_window(dialog)
        if dialog.result:
            self.attachments[index] = dialog.result
            self._refresh_attachments_list()

    def _remove_attachment(self) -> None:
        index = self._selected_attachment_index()
        if index is None:
            messagebox.showinfo("Выбор", "Выберите приложение для удаления.")
            return
        del self.attachments[index]
        self._refresh_attachments_list()

    def _set_default_output_path(self) -> None:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        name = f"Письмо_{date.today().strftime('%Y%m%d')}.docx"
        self.output_path_var.set(str(OUTPUT_DIR / name))

    def _browse_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Сохранить письмо",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
            initialdir=str(OUTPUT_DIR),
            initialfile=Path(self.output_path_var.get()).name or "Письмо.docx",
        )
        if path:
            self.output_path_var.set(path)

    def _generate(self) -> None:
        if not TEMPLATE_PATH.is_file():
            messagebox.showerror("Ошибка", "Шаблон не найден.")
            return

        if not self._run_validation(show_ok=False):
            return

        replacements = self._collect_replacements()
        _, warnings = validate_form(replacements, self.attachments)
        if warnings:
            if not messagebox.askyesno(
                "Рекомендации",
                "Не заполнены рекомендуемые поля:\n\n• "
                + "\n• ".join(warnings)
                + "\n\nВсё равно сгенерировать документ?",
            ):
                return

        output = Path(self.output_path_var.get().strip())
        if output.suffix.lower() != ".docx":
            output = output.with_suffix(".docx")
            self.output_path_var.set(str(output))

        try:
            remaining = generate_letter(
                TEMPLATE_PATH,
                output,
                replacements,
                attachments=self.attachments,
            )
        except Exception as exc:
            messagebox.showerror("Ошибка генерации", str(exc))
            return

        msg = f"Документ сохранён:\n{output}"
        if self.attachments:
            msg += f"\n\nПриложений: {len(self.attachments)}"
        if remaining:
            msg += f"\n\nНе заменены: {', '.join(sorted(remaining))}"

        self.status_var.set(f"Сохранено: {output.name}")
        self.status_dot.configure(fg=COLORS["success"])
        messagebox.showinfo("Готово", msg)
        if messagebox.askyesno("Открыть файл?", "Открыть документ в Word?"):
            os.startfile(output)

    def _open_output_dir(self) -> None:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        os.startfile(OUTPUT_DIR)


def main() -> None:
    app = LetterGeneratorApp()
    app.mainloop()


if __name__ == "__main__":
    main()
