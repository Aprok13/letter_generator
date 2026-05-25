"""Цветовая схема и стили интерфейса."""

from __future__ import annotations

import tkinter as tk
from tkinter import ttk

# Палитра
COLORS = {
    "bg": "#eef2f7",
    "surface": "#ffffff",
    "surface_alt": "#f8fafc",
    "header": "#1e3a5f",
    "header_sub": "#94a3b8",
    "primary": "#2563eb",
    "primary_hover": "#1d4ed8",
    "primary_text": "#ffffff",
    "secondary": "#e2e8f0",
    "secondary_text": "#334155",
    "accent": "#0ea5e9",
    "text": "#0f172a",
    "text_muted": "#64748b",
    "border": "#cbd5e1",
    "border_focus": "#2563eb",
    "error_bg": "#fef2f2",
    "error_border": "#fca5a5",
    "success": "#059669",
    "preview_bg": "#fffef8",
    "preview_border": "#d4c4a8",
    "preview_header": "#f5f0e6",
    "list_select": "#dbeafe",
    "footer": "#f1f5f9",
}

FONTS = {
    "title": ("Segoe UI", 18, "bold"),
    "subtitle": ("Segoe UI", 10),
    "heading": ("Segoe UI", 11, "bold"),
    "label": ("Segoe UI", 9),
    "label_req": ("Segoe UI", 9, "bold"),
    "entry": ("Segoe UI", 10),
    "body": ("Segoe UI", 10),
    "preview": ("Cascadia Mono", 10),
    "button": ("Segoe UI", 10),
    "button_primary": ("Segoe UI", 10, "bold"),
    "status": ("Segoe UI", 9),
    "group": ("Segoe UI", 10, "bold"),
}


def setup_theme(root: tk.Tk) -> ttk.Style:
    """Применяет тему ко всему приложению. Возвращает объект Style."""
    root.configure(bg=COLORS["bg"])

    style = ttk.Style(root)
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    c = COLORS
    f = FONTS

    style.configure(".", background=c["bg"], foreground=c["text"], font=f["body"])
    style.configure("TFrame", background=c["bg"])
    style.configure("Card.TFrame", background=c["surface"])
    style.configure("Header.TFrame", background=c["header"])
    style.configure("Footer.TFrame", background=c["footer"])
    style.configure("PreviewCard.TFrame", background=c["preview_header"])

    style.configure("TLabel", background=c["bg"], foreground=c["text"], font=f["label"])
    style.configure("Card.TLabel", background=c["surface"], foreground=c["text"])
    style.configure("Muted.TLabel", background=c["bg"], foreground=c["text_muted"], font=f["status"])
    style.configure("CardMuted.TLabel", background=c["surface"], foreground=c["text_muted"])
    style.configure("HeaderTitle.TLabel", background=c["header"], foreground="#ffffff", font=f["title"])
    style.configure("HeaderSub.TLabel", background=c["header"], foreground=c["header_sub"], font=f["subtitle"])
    style.configure("PreviewTitle.TLabel", background=c["preview_header"], foreground=c["text"], font=f["heading"])
    style.configure("Section.TLabel", background=c["surface"], foreground=c["primary"], font=f["group"])

    style.configure(
        "TLabelframe",
        background=c["surface"],
        bordercolor=c["border"],
        relief="solid",
        borderwidth=1,
    )
    style.configure(
        "TLabelframe.Label",
        background=c["surface"],
        foreground=c["primary"],
        font=f["group"],
    )

    style.configure(
        "TEntry",
        fieldbackground=c["surface"],
        foreground=c["text"],
        bordercolor=c["border"],
        lightcolor=c["border"],
        darkcolor=c["border"],
        padding=6,
        font=f["entry"],
    )
    style.map(
        "TEntry",
        bordercolor=[("focus", c["border_focus"])],
        lightcolor=[("focus", c["border_focus"])],
    )

    _btn_anchor = {"anchor": "center"}

    style.configure(
        "TButton",
        background=c["secondary"],
        foreground=c["secondary_text"],
        bordercolor=c["border"],
        padding=(16, 9),
        font=f["button"],
        **_btn_anchor,
    )
    style.map(
        "TButton",
        background=[("active", "#cbd5e1"), ("pressed", "#94a3b8")],
    )

    style.configure(
        "Primary.TButton",
        background=c["primary"],
        foreground=c["primary_text"],
        bordercolor=c["primary"],
        padding=(20, 10),
        font=f["button_primary"],
        **_btn_anchor,
    )
    style.map(
        "Primary.TButton",
        background=[("active", c["primary_hover"]), ("pressed", "#1e40af")],
        bordercolor=[("active", c["primary_hover"])],
    )

    style.configure(
        "Accent.TButton",
        background=c["surface"],
        foreground=c["primary"],
        bordercolor=c["primary"],
        padding=(16, 9),
        **_btn_anchor,
    )
    style.map(
        "Accent.TButton",
        background=[("active", "#eff6ff")],
    )

    style.configure("TPanedwindow", background=c["bg"])
    style.configure("Sash.TPanedwindow", sashthickness=6, background=c["border"])

    style.configure(
        "Vertical.TScrollbar",
        background=c["secondary"],
        troughcolor=c["surface_alt"],
        bordercolor=c["bg"],
        arrowcolor=c["text_muted"],
    )

    return style


def style_text_widget(
    widget: tk.Text,
    *,
    multiline: bool = False,
    readonly: bool = False,
) -> None:
    c = COLORS
    widget.configure(
        font=FONTS["entry"] if multiline else FONTS["preview"],
        bg=c["surface"] if not readonly else c["preview_bg"],
        fg=c["text"],
        relief="flat",
        highlightthickness=1,
        highlightbackground=c["border"],
        highlightcolor=c["border_focus"],
        insertbackground=c["primary"],
        selectbackground=c["list_select"],
        padx=10,
        pady=8,
    )
    if readonly:
        widget.configure(state=tk.DISABLED)


def style_listbox(widget: tk.Listbox) -> None:
    c = COLORS
    widget.configure(
        font=FONTS["entry"],
        bg=c["surface_alt"],
        fg=c["text"],
        selectbackground=c["list_select"],
        selectforeground=c["text"],
        relief="flat",
        highlightthickness=1,
        highlightbackground=c["border"],
        highlightcolor=c["border_focus"],
        activestyle="none",
        borderwidth=0,
    )


def bind_mousewheel(canvas: tk.Canvas, widget: tk.Widget) -> None:
    def _on_mousewheel(event: tk.Event) -> None:
        canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _bind(_event: tk.Event | None = None) -> None:
        canvas.bind_all("<MouseWheel>", _on_mousewheel, add="+")

    def _unbind(_event: tk.Event | None = None) -> None:
        canvas.unbind_all("<MouseWheel>")

    widget.bind("<Enter>", _bind)
    widget.bind("<Leave>", _unbind)
