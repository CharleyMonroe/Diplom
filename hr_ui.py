
import tkinter as tk
from tkinter import ttk

class Theme:
    PRIMARY = "#2563eb"
    PRIMARY_DARK = "#1d4ed8"
    PRIMARY_LIGHT = "#dbeafe"

    SUCCESS = "#10b981"
    SUCCESS_DARK = "#059669"
    SUCCESS_LIGHT = "#d1fae5"

    DANGER = "#ef4444"
    DANGER_DARK = "#dc2626"
    DANGER_LIGHT = "#fee2e2"

    WARNING = "#f59e0b"
    WARNING_LIGHT = "#fef3c7"

    INFO = "#06b6d4"

    BG = "#f1f5f9"
    BG_CARD = "#ffffff"
    SIDEBAR_BG = "#1e293b"
    SIDEBAR_HOVER = "#334155"
    SIDEBAR_ACTIVE = "#2563eb"

    TEXT = "#0f172a"
    TEXT_SECONDARY = "#475569"
    TEXT_MUTED = "#94a3b8"
    TEXT_WHITE = "#ffffff"

    BORDER = "#e2e8f0"
    HOVER = "#f8fafc"
    ROW_ALT = "#f8fafc"

    FONT = "Segoe UI"
    FONT_TITLE = (FONT, 22, "bold")
    FONT_HEADING = (FONT, 16, "bold")
    FONT_SUBHEADING = (FONT, 13, "bold")
    FONT_BODY = (FONT, 10)
    FONT_BODY_BOLD = (FONT, 10, "bold")
    FONT_SMALL = (FONT, 9)
    FONT_BUTTON = (FONT, 10, "bold")

class ModernButton(tk.Button):

    STYLES = {
        "primary": (Theme.PRIMARY, Theme.PRIMARY_DARK, Theme.TEXT_WHITE),
        "success": (Theme.SUCCESS, Theme.SUCCESS_DARK, Theme.TEXT_WHITE),
        "danger":  (Theme.DANGER,  Theme.DANGER_DARK,  Theme.TEXT_WHITE),
        "warning": (Theme.WARNING, "#d97706",          Theme.TEXT_WHITE),
        "ghost":   (Theme.BG_CARD, Theme.HOVER,        Theme.TEXT),
        "dark":    (Theme.SIDEBAR_BG, Theme.SIDEBAR_HOVER, Theme.TEXT_WHITE),
    }

    def __init__(self, parent, text="", command=None, style="primary",
                 width=None, padx=16, pady=8, **kwargs):
        bg, hover_bg, fg = self.STYLES.get(style, self.STYLES["primary"])
        super().__init__(
            parent, text=text, command=command,
            bg=bg, fg=fg,
            activebackground=hover_bg, activeforeground=fg,
            font=Theme.FONT_BUTTON,
            relief="flat", bd=0, cursor="hand2",
            padx=padx, pady=pady,
            width=width, **kwargs,
        )
        self._bg = bg
        self._hover_bg = hover_bg
        self.bind("<Enter>", lambda e: self.config(bg=self._hover_bg))
        self.bind("<Leave>", lambda e: self.config(bg=self._bg))

class ModernEntry(tk.Frame):

    def __init__(self, parent, placeholder="", show=None, width=None, **kwargs):
        super().__init__(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                         highlightbackground=Theme.BORDER,
                         highlightcolor=Theme.PRIMARY, highlightthickness=1)
        self.entry = tk.Entry(
            self, bd=0, relief="flat",
            bg=Theme.BG_CARD, fg=Theme.TEXT,
            font=Theme.FONT_BODY, show=show,
            insertbackground=Theme.PRIMARY,
        )
        self.entry.pack(fill=tk.BOTH, expand=True, padx=10, pady=7)
        if width:
            self.entry.config(width=width)
        self.entry.bind("<FocusIn>",
                        lambda e: self.config(highlightbackground=Theme.PRIMARY))
        self.entry.bind("<FocusOut>",
                        lambda e: self.config(highlightbackground=Theme.BORDER))

    def get(self):
        return self.entry.get()

    def set(self, value):
        self.entry.delete(0, tk.END)
        self.entry.insert(0, value)

    def focus(self):
        self.entry.focus()

def create_card(parent, padding=20):
    card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                    highlightbackground=Theme.BORDER, highlightthickness=1)
    inner = tk.Frame(card, bg=Theme.BG_CARD)
    inner.pack(fill=tk.BOTH, expand=True, padx=padding, pady=padding)
    card.inner = inner
    return card

def create_stat_card(parent, title, value, color=None, icon="📊"):
    color = color or Theme.PRIMARY
    card = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                    highlightbackground=Theme.BORDER, highlightthickness=1)
    tk.Frame(card, bg=color, width=4).pack(side=tk.LEFT, fill=tk.Y)
    inner = tk.Frame(card, bg=Theme.BG_CARD)
    inner.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=16, pady=14)
    top = tk.Frame(inner, bg=Theme.BG_CARD)
    top.pack(fill=tk.X)
    tk.Label(top, text=icon, font=(Theme.FONT, 16),
             bg=Theme.BG_CARD).pack(side=tk.LEFT)
    tk.Label(top, text=title, font=Theme.FONT_SMALL,
             bg=Theme.BG_CARD, fg=Theme.TEXT_SECONDARY
             ).pack(side=tk.LEFT, padx=(8, 0))
    val_text = str(value)
    size = 22 if len(val_text) <= 6 else (18 if len(val_text) <= 10 else 15)
    tk.Label(inner, text=val_text, font=(Theme.FONT, size, "bold"),
             bg=Theme.BG_CARD, fg=Theme.TEXT).pack(anchor="w", pady=(4, 0))
    return card

def setup_ttk_styles():
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except tk.TclError:
        pass

    style.configure(
        "Modern.Treeview",
        background=Theme.BG_CARD,
        foreground=Theme.TEXT,
        fieldbackground=Theme.BG_CARD,
        borderwidth=0,
        rowheight=34,
        font=Theme.FONT_BODY,
    )
    style.configure(
        "Modern.Treeview.Heading",
        background=Theme.HOVER,
        foreground=Theme.TEXT_SECONDARY,
        font=Theme.FONT_BODY_BOLD,
        padding=(10, 8),
        borderwidth=0,
        relief="flat",
    )
    style.map(
        "Modern.Treeview",
        background=[("selected", Theme.PRIMARY_LIGHT)],
        foreground=[("selected", Theme.TEXT)],
    )
    style.map("Modern.Treeview.Heading", background=[("active", Theme.BORDER)])

    style.configure("Modern.TNotebook", background=Theme.BG, borderwidth=0)
    style.configure(
        "Modern.TNotebook.Tab",
        padding=(18, 10),
        font=Theme.FONT_BODY_BOLD,
        background=Theme.BG,
        foreground=Theme.TEXT_SECONDARY,
        borderwidth=0,
    )
    style.map(
        "Modern.TNotebook.Tab",
        background=[("selected", Theme.BG_CARD)],
        foreground=[("selected", Theme.PRIMARY)],
        expand=[("selected", [1, 1, 1, 0])],
    )

    style.configure("Modern.Vertical.TScrollbar", background=Theme.BG,
                    troughcolor=Theme.BG, bordercolor=Theme.BG,
                    arrowcolor=Theme.TEXT_SECONDARY)

    style.configure("TCombobox",
                    fieldbackground=Theme.BG_CARD,
                    background=Theme.BG_CARD)

def create_treeview(parent, columns, column_widths=None, height=15):
    frame = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                     highlightbackground=Theme.BORDER, highlightthickness=1)
    tree = ttk.Treeview(
        frame, columns=columns, show="headings", height=height,
        style="Modern.Treeview",
    )
    for i, col in enumerate(columns):
        tree.heading(col, text=col)
        w = column_widths[i] if column_widths and i < len(column_widths) else 150
        tree.column(col, width=w, anchor="w")
    sb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview,
                       style="Modern.Vertical.TScrollbar")
    tree.configure(yscrollcommand=sb.set)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    sb.pack(side=tk.RIGHT, fill=tk.Y)

    tree.tag_configure("even", background=Theme.BG_CARD)
    tree.tag_configure("odd", background=Theme.ROW_ALT)
    return frame, tree

def insert_row(tree, values):
    idx = len(tree.get_children())
    tag = "even" if idx % 2 == 0 else "odd"
    return tree.insert("", tk.END, values=values, tags=(tag,))

def create_header(parent, title, subtitle=None, icon="🏢"):
    header = tk.Frame(parent, bg=Theme.BG)
    top = tk.Frame(header, bg=Theme.BG)
    top.pack(fill=tk.X)
    tk.Label(top, text=icon, font=(Theme.FONT, 28),
             bg=Theme.BG).pack(side=tk.LEFT)
    text_box = tk.Frame(top, bg=Theme.BG)
    text_box.pack(side=tk.LEFT, padx=(12, 0))
    tk.Label(text_box, text=title, font=Theme.FONT_TITLE,
             bg=Theme.BG, fg=Theme.TEXT).pack(anchor="w")
    if subtitle:
        tk.Label(text_box, text=subtitle, font=Theme.FONT_BODY,
                 bg=Theme.BG, fg=Theme.TEXT_SECONDARY).pack(anchor="w")
    return header

def create_search_bar(parent, on_search):
    bar = tk.Frame(parent, bg=Theme.BG_CARD, bd=1, relief="solid",
                   highlightbackground=Theme.BORDER, highlightthickness=1)
    tk.Label(bar, text="🔍", font=(Theme.FONT, 11),
             bg=Theme.BG_CARD, fg=Theme.TEXT_MUTED
             ).pack(side=tk.LEFT, padx=(10, 4), pady=6)
    var = tk.StringVar()
    entry = tk.Entry(bar, bd=0, relief="flat", bg=Theme.BG_CARD,
                     fg=Theme.TEXT, font=Theme.FONT_BODY, textvariable=var,
                     insertbackground=Theme.PRIMARY)
    entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10), pady=7)
    var.trace_add("write", lambda *a: on_search(var.get()))
    return bar, var

def make_scrollable(parent):
    outer = tk.Frame(parent, bg=Theme.BG)
    canvas = tk.Canvas(outer, bg=Theme.BG, highlightthickness=0, bd=0)
    sb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview,
                       style="Modern.Vertical.TScrollbar")
    inner = tk.Frame(canvas, bg=Theme.BG)

    window_id = canvas.create_window((0, 0), window=inner, anchor="nw")
    canvas.configure(yscrollcommand=sb.set)

    def _on_configure(e):
        canvas.configure(scrollregion=canvas.bbox("all"))
    inner.bind("<Configure>", _on_configure)

    def _on_canvas_configure(e):
        canvas.itemconfigure(window_id, width=e.width)
    canvas.bind("<Configure>", _on_canvas_configure)

    def _on_mousewheel(e):
        delta = -1 if (e.num == 5 or e.delta < 0) else 1
        canvas.yview_scroll(-delta, "units")

    def _bind_mw(_e=None):
        canvas.bind_all("<MouseWheel>", _on_mousewheel)
        canvas.bind_all("<Button-4>", _on_mousewheel)
        canvas.bind_all("<Button-5>", _on_mousewheel)

    def _unbind_mw(_e=None):
        canvas.unbind_all("<MouseWheel>")
        canvas.unbind_all("<Button-4>")
        canvas.unbind_all("<Button-5>")

    canvas.bind("<Enter>", _bind_mw)
    canvas.bind("<Leave>", _unbind_mw)

    canvas.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    return outer, inner
