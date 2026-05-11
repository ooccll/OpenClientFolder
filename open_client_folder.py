import json
import os
import re
import subprocess
import sys
import tkinter as tk
import tkinter.font as tkfont
from tkinter import ttk, filedialog, messagebox
import openpyxl

if getattr(sys, 'frozen', False):
    _APP_DIR = os.path.dirname(sys.executable)
else:
    _APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(_APP_DIR, "config.json")

UI = {
    "window_bg": "#F6F8FB",
    "panel_bg": "#FFFFFF",
    "header_bg": "#EAF1F8",
    "header_border": "#D7DEE8",
    "grid": "#E3E8F0",
    "text": "#1F2937",
    "muted_text": "#475569",
    "selected_row": "#DCEBFF",
    "hover_border": "#4D9CFF",
    "selected_border": "#0B5CAD",
    "path_exists": "#1F8A3B",
    "path_missing": "#C62828",
    "accent": "#1D64D8",
    "accent_hover": "#0B5CAD",
    "tip_bg": "#FFFBEA",
    "tip_border": "#D8C66A",
}


class PathTable(tk.Frame):
    HEADER_HEIGHT = 36
    ROW_HEIGHT = 31
    PAD_X = 10
    DESC_MIN_WIDTH = 100
    TEXT_MIN_WIDTH = 160
    TEXT_MAX_WIDTH = 340
    PATH_MIN_WIDTH = 260
    PATH_PREFERRED_WIDTH = 360
    HEADER_RESIZE_HITBOX = 5

    def __init__(self, master, open_path_callback):
        super().__init__(
            master,
            background=UI["panel_bg"],
            highlightbackground=UI["header_border"],
            highlightthickness=1,
            bd=0,
        )
        self.open_path_callback = open_path_callback
        self.columns = []
        self.rows = []
        self.column_widths = []
        self.selected_cell = None
        self.hover_cell = None
        self.selection_tip = None
        self.selection_tip_label = None
        self.manual_column_widths = {}
        self.dragging_column = None
        self.drag_start_x = 0
        self.drag_start_width = 0
        self.vbar_visible = True
        self.hbar_visible = True

        self.body_font = tkfont.Font(family="Microsoft YaHei UI", size=12)
        self.header_font = tkfont.Font(family="Microsoft YaHei UI", size=12, weight="bold")

        self.header_canvas = tk.Canvas(
            self, height=self.HEADER_HEIGHT, highlightthickness=0,
            background=UI["header_bg"]
        )
        self.body_canvas = tk.Canvas(
            self, highlightthickness=0, background=UI["panel_bg"], takefocus=True
        )
        self.vbar = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self._yview)
        self.hbar = ttk.Scrollbar(self, orient=tk.HORIZONTAL, command=self._xview)

        self.header_canvas.grid(row=0, column=0, sticky="ew")
        self.body_canvas.grid(row=1, column=0, sticky="nsew")
        self.vbar.grid(row=1, column=1, sticky="ns")
        self.hbar.grid(row=2, column=0, sticky="ew")
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        self.body_canvas.configure(
            yscrollcommand=self.vbar.set,
            xscrollcommand=self.hbar.set,
        )
        self.header_canvas.configure(xscrollcommand=self.hbar.set)

        self.header_canvas.bind("<Configure>", self._on_configure)
        self.header_canvas.bind("<Motion>", self._on_header_motion)
        self.header_canvas.bind("<Button-1>", self._on_header_press)
        self.header_canvas.bind("<B1-Motion>", self._on_header_drag)
        self.header_canvas.bind("<ButtonRelease-1>", self._on_header_release)
        self.header_canvas.bind("<Leave>", self._on_header_leave)
        self.body_canvas.bind("<Configure>", self._on_configure)
        self.body_canvas.bind("<Button-1>", self._on_click)
        self.body_canvas.bind("<Double-1>", self._on_double_click)
        self.body_canvas.bind("<Motion>", self._on_motion)
        self.body_canvas.bind("<Leave>", self._on_leave)
        self.body_canvas.bind("<MouseWheel>", self._on_mousewheel)
        self.body_canvas.bind("<Shift-MouseWheel>", self._on_shift_mousewheel)
        self.body_canvas.bind("<Left>", lambda _event: self._move_selection(0, -1))
        self.body_canvas.bind("<Right>", lambda _event: self._move_selection(0, 1))
        self.body_canvas.bind("<Up>", lambda _event: self._move_selection(-1, 0))
        self.body_canvas.bind("<Down>", lambda _event: self._move_selection(1, 0))

    def set_data(self, columns, rows):
        self._hide_selection_tip()
        self.columns = columns
        self.rows = rows
        self.selected_cell = None
        self.hover_cell = None
        self.manual_column_widths.clear()
        self.dragging_column = None
        self.body_canvas.yview_moveto(0)
        self.body_canvas.xview_moveto(0)
        self.header_canvas.xview_moveto(0)
        self._redraw()

    def _on_configure(self, _event=None):
        self._redraw()
        self._update_selection_tip()

    def _xview(self, *args):
        self.header_canvas.xview(*args)
        self.body_canvas.xview(*args)
        self._update_selection_tip()

    def _yview(self, *args):
        self.body_canvas.yview(*args)
        self._update_selection_tip()

    def _on_mousewheel(self, event):
        self.body_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        self._update_selection_tip()
        return "break"

    def _on_shift_mousewheel(self, event):
        self._xview("scroll", int(-1 * (event.delta / 120)), "units")
        return "break"

    def _on_header_motion(self, event):
        if self.dragging_column is not None:
            return
        if self._column_resize_at(event.x) is None:
            self.header_canvas.configure(cursor="")
        else:
            self.header_canvas.configure(cursor="sb_h_double_arrow")

    def _on_header_press(self, event):
        col_idx = self._column_resize_at(event.x)
        if col_idx is None:
            return

        self.dragging_column = col_idx
        self.drag_start_x = self.header_canvas.canvasx(event.x)
        self.drag_start_width = self.column_widths[col_idx]
        self.header_canvas.configure(cursor="sb_h_double_arrow")
        self._hide_selection_tip()
        return "break"

    def _on_header_drag(self, event):
        if self.dragging_column is None:
            return

        col_idx = self.dragging_column
        delta = self.header_canvas.canvasx(event.x) - self.drag_start_x
        width = max(self._column_min_width(col_idx), int(self.drag_start_width + delta))
        self.column_widths[col_idx] = width
        self.manual_column_widths[self.columns[col_idx]["key"]] = width
        self._draw_header()
        self._draw_body()
        return "break"

    def _on_header_release(self, event):
        if self.dragging_column is not None:
            self.dragging_column = None
            self._update_selection_tip()
        self._on_header_motion(event)
        return "break"

    def _on_header_leave(self, _event):
        if self.dragging_column is None:
            self.header_canvas.configure(cursor="")

    def _move_selection(self, row_delta, col_delta):
        if not self.rows or not self.column_widths:
            return "break"

        if self.selected_cell is None:
            row_idx, col_idx = 0, 0
        else:
            row_idx, col_idx = self.selected_cell
            row_idx = max(0, min(len(self.rows) - 1, row_idx + row_delta))
            col_idx = max(0, min(len(self.column_widths) - 1, col_idx + col_delta))

        self.selected_cell = (row_idx, col_idx)
        self._ensure_cell_visible(row_idx, col_idx)
        self._draw_body()
        self._update_selection_tip()
        return "break"

    def _on_click(self, event):
        row_idx = self._row_at(event.y)
        col_idx = self._column_at(event.x)
        self.body_canvas.focus_set()
        if row_idx is None or col_idx is None:
            self.selected_cell = None
            self.hover_cell = None
        else:
            self.selected_cell = (row_idx, col_idx)
            self.hover_cell = self.selected_cell
        self._draw_body()
        self._update_selection_tip()

    def _on_double_click(self, event):
        row_idx = self._row_at(event.y)
        col_idx = self._column_at(event.x)
        if row_idx is None or col_idx is None:
            return

        self.selected_cell = (row_idx, col_idx)
        self.hover_cell = self.selected_cell
        self._draw_body()
        self._update_selection_tip()

        cell = self.rows[row_idx]["cells"][col_idx]
        if cell.get("kind") != "path":
            return

        full_path = cell.get("full_path", "")
        if full_path:
            self.open_path_callback(full_path)

    def _on_motion(self, event):
        row_idx = self._row_at(event.y)
        col_idx = self._column_at(event.x)
        hover_cell = (row_idx, col_idx) if row_idx is not None and col_idx is not None else None
        if hover_cell != self.hover_cell:
            self.hover_cell = hover_cell
            self._draw_body()
            self._update_selection_tip()

    def _on_leave(self, _event):
        if self.hover_cell is not None:
            self.hover_cell = None
            self._draw_body()
        self._hide_selection_tip()

    def _row_at(self, y):
        canvas_y = self.body_canvas.canvasy(y)
        row_idx = int(canvas_y // self.ROW_HEIGHT)
        if 0 <= row_idx < len(self.rows):
            return row_idx
        return None

    def _column_at(self, x):
        canvas_x = self.body_canvas.canvasx(x)
        pos = 0
        for idx, width in enumerate(self.column_widths):
            if pos <= canvas_x < pos + width:
                return idx
            pos += width
        return None

    def _column_resize_at(self, x):
        if not self.column_widths:
            return None

        canvas_x = self.header_canvas.canvasx(x)
        pos = 0
        for idx, width in enumerate(self.column_widths):
            pos += width
            if abs(canvas_x - pos) <= self.HEADER_RESIZE_HITBOX:
                return idx
        return None

    def _redraw(self):
        self._calculate_column_widths()
        self._draw_header()
        self._draw_body()
        self._update_scrollbars()

    def _update_scrollbars(self):
        content_width = sum(self.column_widths)
        content_height = len(self.rows) * self.ROW_HEIGHT
        viewport_width = max(self.body_canvas.winfo_width(), 1)
        viewport_height = max(self.body_canvas.winfo_height(), 1)
        if viewport_width <= 1 or viewport_height <= 1:
            return

        need_hbar = content_width > viewport_width + 1
        need_vbar = content_height > viewport_height + 1
        changed = False

        if need_vbar != self.vbar_visible:
            if need_vbar:
                self.vbar.grid(row=1, column=1, sticky="ns")
            else:
                self.vbar.grid_remove()
                self.body_canvas.yview_moveto(0)
            self.vbar_visible = need_vbar
            changed = True

        if need_hbar != self.hbar_visible:
            if need_hbar:
                self.hbar.grid(row=2, column=0, sticky="ew")
            else:
                self.hbar.grid_remove()
                self.header_canvas.xview_moveto(0)
                self.body_canvas.xview_moveto(0)
            self.hbar_visible = need_hbar
            changed = True

        if changed:
            self.after_idle(self._redraw)

    def _calculate_column_widths(self):
        widths = []
        min_widths = []
        full_widths = []
        text_indices = []
        path_indices = []
        for col_idx, col in enumerate(self.columns):
            kind = col.get("kind")
            full_width = self._full_column_width(col_idx, col["header"])
            header_width = self.header_font.measure(col["header"]) + self.PAD_X * 2
            if kind == "path":
                auto_width = max(self.PATH_PREFERRED_WIDTH, header_width)
                min_width = max(self.PATH_MIN_WIDTH, header_width)
                widths.append(auto_width)
                min_widths.append(min_width)
                full_widths.append(max(full_width, header_width))
            elif col.get("key") == "desc":
                auto_width = min(full_width, self.TEXT_MAX_WIDTH)
                min_width = min(auto_width, self.TEXT_MIN_WIDTH)
                widths.append(auto_width)
                min_widths.append(min_width)
                full_widths.append(full_width)
            else:
                auto_width = min(full_width, self.TEXT_MAX_WIDTH)
                min_width = min(auto_width, self.TEXT_MIN_WIDTH)
                widths.append(auto_width)
                min_widths.append(min_width)
                full_widths.append(full_width)

            manual_width = self.manual_column_widths.get(col["key"])
            if manual_width is not None:
                widths[col_idx] = max(manual_width, min_widths[col_idx])
                continue

            if kind == "path":
                path_indices.append(col_idx)
            else:
                text_indices.append(col_idx)

        viewport_width = max(self.body_canvas.winfo_width(), 1)
        delta = viewport_width - sum(widths)
        if delta < 0:
            deficit = -delta
            deficit = self._shrink_widths(widths, min_widths, text_indices, deficit)
            self._shrink_widths(widths, min_widths, path_indices, deficit)
        elif delta > 0 and widths:
            self._distribute_extra_width(widths, full_widths, delta)

        self.column_widths = widths

    def _column_min_width(self, col_idx):
        col = self.columns[col_idx]
        header_width = self.header_font.measure(col["header"]) + self.PAD_X * 2
        if col.get("kind") == "path":
            return max(self.PATH_MIN_WIDTH, header_width)

        auto_width = min(self._full_column_width(col_idx, col["header"]), self.TEXT_MAX_WIDTH)
        return min(auto_width, self.TEXT_MIN_WIDTH)

    def _full_column_width(self, col_idx, header):
        max_width = self.header_font.measure(header) + self.PAD_X * 2
        for row in self.rows:
            max_width = max(max_width, self.body_font.measure(row["cells"][col_idx]["text"]) + self.PAD_X * 2)
        return max_width

    @staticmethod
    def _distribute_extra_width(widths, full_widths, extra_width):
        while extra_width > 0:
            expandable = [idx for idx, width in enumerate(widths) if width < full_widths[idx]]
            if not expandable:
                break

            share = max(1, (extra_width + len(expandable) - 1) // len(expandable))
            changed = 0
            for idx in expandable:
                grow = min(full_widths[idx] - widths[idx], share)
                widths[idx] += grow
                extra_width -= grow
                changed += grow
                if extra_width <= 0:
                    break
            if changed == 0:
                break

    @staticmethod
    def _shrink_widths(widths, min_widths, indices, deficit):
        while deficit > 0:
            adjustable = [idx for idx in indices if widths[idx] > min_widths[idx]]
            if not adjustable:
                break

            share = max(1, (deficit + len(adjustable) - 1) // len(adjustable))
            changed = 0
            for idx in adjustable:
                shrink = min(widths[idx] - min_widths[idx], share)
                widths[idx] -= shrink
                deficit -= shrink
                changed += shrink
                if deficit <= 0:
                    break
            if changed == 0:
                break
        return deficit

    def _draw_header(self):
        self.header_canvas.delete("all")
        total_width = max(sum(self.column_widths), self.header_canvas.winfo_width())
        self.header_canvas.configure(scrollregion=(0, 0, total_width, self.HEADER_HEIGHT))

        x = 0
        for col, width in zip(self.columns, self.column_widths):
            self.header_canvas.create_rectangle(
                x, 0, x + width, self.HEADER_HEIGHT,
                fill=UI["header_bg"], outline=UI["header_border"]
            )
            text = self._ellipsize(col["header"], width - self.PAD_X * 2, self.header_font)
            self.header_canvas.create_text(
                x + self.PAD_X, self.HEADER_HEIGHT // 2,
                text=text, anchor="w", fill=UI["text"], font=self.header_font
            )
            x += width

    def _draw_body(self):
        self.body_canvas.delete("all")
        total_width = max(sum(self.column_widths), self.body_canvas.winfo_width())
        total_height = max(len(self.rows) * self.ROW_HEIGHT, self.body_canvas.winfo_height())
        self.body_canvas.configure(scrollregion=(0, 0, total_width, total_height))

        y = 0
        for row_idx, row in enumerate(self.rows):
            bg = UI["selected_row"] if self.selected_cell and self.selected_cell[0] == row_idx else UI["panel_bg"]
            self.body_canvas.create_rectangle(
                0, y, total_width, y + self.ROW_HEIGHT,
                fill=bg, outline=UI["grid"]
            )

            x = 0
            for col_idx, (cell, width) in enumerate(zip(row["cells"], self.column_widths)):
                self.body_canvas.create_line(x, y, x, y + self.ROW_HEIGHT, fill=UI["grid"])
                fill = self._cell_color(cell)
                text = self._ellipsize(
                    cell.get("text", ""),
                    width - self.PAD_X * 2,
                    self.body_font,
                )
                self.body_canvas.create_text(
                    x + self.PAD_X, y + self.ROW_HEIGHT // 2,
                    text=text, anchor="w", fill=fill, font=self.body_font
                )
                x += width
            self.body_canvas.create_line(x, y, x, y + self.ROW_HEIGHT, fill=UI["grid"])
            y += self.ROW_HEIGHT

        if self.hover_cell and self.hover_cell != self.selected_cell:
            self._draw_cell_border(self.hover_cell, UI["hover_border"], 2)
        if self.selected_cell:
            self._draw_cell_border(self.selected_cell, UI["selected_border"], 3)

    def _draw_cell_border(self, cell_pos, color, width):
        row_idx, col_idx = cell_pos
        if not (0 <= row_idx < len(self.rows)) or not (0 <= col_idx < len(self.column_widths)):
            return

        x1 = sum(self.column_widths[:col_idx])
        y1 = row_idx * self.ROW_HEIGHT
        x2 = x1 + self.column_widths[col_idx]
        y2 = y1 + self.ROW_HEIGHT
        inset = max(1, width // 2)
        self.body_canvas.create_rectangle(
            x1 + inset, y1 + inset,
            x2 - inset, y2 - inset,
            outline=color, width=width,
        )

    def _update_selection_tip(self):
        if not self.selected_cell:
            self._hide_selection_tip()
            return
        if self.hover_cell != self.selected_cell:
            self._hide_selection_tip()
            return

        row_idx, col_idx = self.selected_cell
        if not (0 <= row_idx < len(self.rows)) or not (0 <= col_idx < len(self.column_widths)):
            self._hide_selection_tip()
            return

        cell = self.rows[row_idx]["cells"][col_idx]
        text = cell.get("text", "")
        if not text or self.body_font.measure(text) <= self.column_widths[col_idx] - self.PAD_X * 2:
            self._hide_selection_tip()
            return

        cell_rect = self._cell_canvas_rect(row_idx, col_idx)
        if not self._is_rect_visible(cell_rect):
            self._hide_selection_tip()
            return

        x1, _y1, _x2, y2 = cell_rect
        view_x = self.body_canvas.canvasx(0)
        view_y = self.body_canvas.canvasy(0)
        tip_x = int(self.body_canvas.winfo_rootx() + x1 - view_x)
        tip_y = int(self.body_canvas.winfo_rooty() + y2 - view_y + 4)
        wraplength = max(240, min(900, self.winfo_screenwidth() - tip_x - 40))

        if self.selection_tip is None:
            self.selection_tip = tk.Toplevel(self.body_canvas)
            self.selection_tip.wm_overrideredirect(True)
            self.selection_tip.attributes("-topmost", True)
            self.selection_tip.configure(background=UI["tip_border"])
            self.selection_tip_label = tk.Label(
                self.selection_tip,
                justify=tk.LEFT,
                background=UI["tip_bg"],
                foreground=UI["text"],
                relief=tk.FLAT,
                borderwidth=0,
                font=("Microsoft YaHei UI", 12),
                padx=10,
                pady=6,
            )
            self.selection_tip_label.pack(padx=1, pady=1)

        self.selection_tip_label.configure(
            text=text,
            wraplength=wraplength,
            foreground=self._cell_color(cell),
        )
        self.selection_tip.wm_geometry(f"+{tip_x}+{tip_y}")

    def _hide_selection_tip(self):
        if self.selection_tip is not None:
            self.selection_tip.destroy()
            self.selection_tip = None
            self.selection_tip_label = None

    def _cell_canvas_rect(self, row_idx, col_idx):
        x1 = sum(self.column_widths[:col_idx])
        y1 = row_idx * self.ROW_HEIGHT
        return (x1, y1, x1 + self.column_widths[col_idx], y1 + self.ROW_HEIGHT)

    def _ensure_cell_visible(self, row_idx, col_idx):
        x1, y1, x2, y2 = self._cell_canvas_rect(row_idx, col_idx)
        view_x1 = self.body_canvas.canvasx(0)
        view_y1 = self.body_canvas.canvasy(0)
        view_w = max(self.body_canvas.winfo_width(), 1)
        view_h = max(self.body_canvas.winfo_height(), 1)
        view_x2 = view_x1 + view_w
        view_y2 = view_y1 + view_h
        total_w = max(sum(self.column_widths), view_w, 1)
        total_h = max(len(self.rows) * self.ROW_HEIGHT, view_h, 1)

        if x1 < view_x1:
            self._xview("moveto", self._scroll_fraction(x1, total_w, view_w))
        elif x2 > view_x2:
            self._xview("moveto", self._scroll_fraction(x2 - view_w, total_w, view_w))

        if y1 < view_y1:
            self.body_canvas.yview_moveto(self._scroll_fraction(y1, total_h, view_h))
        elif y2 > view_y2:
            self.body_canvas.yview_moveto(self._scroll_fraction(y2 - view_h, total_h, view_h))

    @staticmethod
    def _scroll_fraction(offset, total, viewport):
        max_offset = max(total - viewport, 1)
        return max(0.0, min(1.0, offset / max_offset))

    def _is_rect_visible(self, rect):
        x1, y1, x2, y2 = rect
        view_x1 = self.body_canvas.canvasx(0)
        view_y1 = self.body_canvas.canvasy(0)
        view_x2 = view_x1 + self.body_canvas.winfo_width()
        view_y2 = view_y1 + self.body_canvas.winfo_height()
        return x2 > view_x1 and x1 < view_x2 and y2 > view_y1 and y1 < view_y2

    @staticmethod
    def _cell_color(cell):
        if cell.get("kind") != "path" or not cell.get("full_path"):
            return UI["text"]
        return UI["path_exists"] if cell.get("exists") else UI["path_missing"]

    @staticmethod
    def _ellipsize(text, max_width, font, tail=False):
        if not text or max_width <= 0:
            return ""
        if font.measure(text) <= max_width:
            return text

        ellipsis = "..."
        if font.measure(ellipsis) > max_width:
            return ""

        lo, hi = 0, len(text)
        best = ""
        while lo <= hi:
            mid = (lo + hi) // 2
            candidate = (ellipsis + text[-mid:]) if tail and mid else (text[:mid] + ellipsis)
            if font.measure(candidate) <= max_width:
                best = candidate
                lo = mid + 1
            else:
                hi = mid - 1
        return best or ellipsis


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("路径查看器 - xlsx路径解析与打开")
        self.minsize(800, 400)
        self.configure(background=UI["window_bg"])

        self.base_path = ""

        self._init_styles()
        self._build_ui()
        self._load_config()

        # 屏幕居中
        self.update_idletasks()
        w, h = 1800, 500
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _init_styles(self):
        self.option_add("*Font", ("Microsoft YaHei UI", 10))
        self.style = ttk.Style(self)
        if "clam" in self.style.theme_names():
            self.style.theme_use("clam")

        self.style.configure(".", font=("Microsoft YaHei UI", 10))
        self.style.configure("Toolbar.TFrame", background=UI["window_bg"])
        self.style.configure("Toolbar.TLabel", background=UI["panel_bg"], foreground=UI["muted_text"])
        self.style.configure(
            "Path.TEntry",
            fieldbackground=UI["panel_bg"],
            foreground=UI["text"],
            bordercolor=UI["header_border"],
            lightcolor=UI["header_border"],
            darkcolor=UI["header_border"],
            padding=(8, 5),
        )
        self.style.configure(
            "Toolbar.TButton",
            background=UI["panel_bg"],
            foreground=UI["text"],
            bordercolor=UI["header_border"],
            lightcolor=UI["header_border"],
            darkcolor=UI["header_border"],
            padding=(12, 6),
        )
        self.style.map(
            "Toolbar.TButton",
            background=[("active", "#F2F6FC"), ("pressed", "#EAF1F8")],
            bordercolor=[("active", UI["accent"])],
        )
        self.style.configure(
            "Accent.TButton",
            background=UI["accent"],
            foreground="#FFFFFF",
            bordercolor=UI["accent"],
            lightcolor=UI["accent"],
            darkcolor=UI["accent"],
            padding=(14, 6),
        )
        self.style.map(
            "Accent.TButton",
            background=[("active", UI["accent_hover"]), ("pressed", UI["accent_hover"])],
            foreground=[("disabled", "#E5E7EB")],
        )
        self.style.configure(
            "Vertical.TScrollbar",
            background="#DDE5EF",
            troughcolor=UI["window_bg"],
            bordercolor=UI["window_bg"],
            arrowcolor=UI["muted_text"],
        )
        self.style.configure(
            "Horizontal.TScrollbar",
            background="#DDE5EF",
            troughcolor=UI["window_bg"],
            bordercolor=UI["window_bg"],
            arrowcolor=UI["muted_text"],
        )

    def _build_ui(self):
        top = ttk.Frame(self, padding=(10, 10, 10, 8), style="Toolbar.TFrame")
        top.pack(fill=tk.X)

        toolbar = tk.Frame(
            top,
            background=UI["panel_bg"],
            highlightbackground=UI["header_border"],
            highlightthickness=1,
            bd=0,
        )
        toolbar.pack(fill=tk.X)
        toolbar.columnconfigure(1, weight=1)

        ttk.Label(toolbar, text="Excel 文件：", style="Toolbar.TLabel").grid(
            row=0, column=0, sticky="w", padx=(12, 8), pady=9
        )
        self.path_var = tk.StringVar(value="")
        self.entry = ttk.Entry(toolbar, textvariable=self.path_var, width=70, style="Path.TEntry")
        self.entry.grid(row=0, column=1, sticky="ew", pady=9)
        ttk.Button(toolbar, text="浏览...", command=self._browse, style="Toolbar.TButton").grid(
            row=0, column=2, padx=(8, 6), pady=9
        )
        ttk.Button(toolbar, text="加载", command=self._load, style="Accent.TButton").grid(
            row=0, column=3, padx=(0, 12), pady=9
        )

        self.table = PathTable(self, self._open_path)
        self.table.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))

    def _load_config(self):
        if os.path.isfile(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                saved = cfg.get("last_file", "")
                if saved and os.path.isfile(saved):
                    self.path_var.set(saved)
                    self._load()
            except Exception:
                pass

    def _save_config(self):
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump({"last_file": self.path_var.get().strip()}, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _browse(self):
        fp = filedialog.askopenfilename(
            title="选择xlsx文件",
            filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
        )
        if fp:
            self.path_var.set(fp)

    def _load(self):
        fp = self.path_var.get().strip()
        if not fp:
            messagebox.showwarning("提示", "请选择xlsx文件")
            return
        if not os.path.isfile(fp):
            messagebox.showerror("错误", f"文件不存在：{fp}")
            return

        try:
            wb = openpyxl.load_workbook(fp, data_only=True)
        except Exception as e:
            messagebox.showerror("错误", f"读取文件失败：{e}")
            return

        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column, values_only=False))

        columns, table_rows = self._parse_rows(rows)
        self.table.set_data(columns, table_rows)

        wb.close()
        self._save_config()

    def _parse_rows(self, rows):
        self.base_path = ""
        if rows:
            a1_val = str(rows[0][0].value or "")
            m = re.search(r'([A-Za-z]:\\[^\s：:]*)', a1_val)
            if m:
                self.base_path = m.group(1).rstrip("\\") + "\\"

        columns = self._build_columns(rows)
        data_columns = columns[1:]

        # 按描述分组，保留原有同名描述合并行为。
        groups = {}
        group_order = []
        for row_idx in range(2, len(rows)):
            row = rows[row_idx]
            desc = str(row[0].value or "").strip() if row[0].value else ""
            if not self._row_has_content(row, columns):
                continue

            group_key = desc if desc else f"__row_{row_idx}"
            if group_key not in groups:
                groups[group_key] = {
                    "desc": desc,
                    "path_values": {col["key"]: [] for col in data_columns if col["kind"] == "path"},
                    "text_values": {col["key"]: "" for col in data_columns if col["kind"] == "text"},
                }
                group_order.append(group_key)

            group = groups[group_key]
            for col in data_columns:
                col_idx = col["source_col"]
                if col_idx >= len(row):
                    continue
                cell_val = str(row[col_idx].value or "").strip() if row[col_idx].value else ""
                if not cell_val:
                    continue
                if col["kind"] == "path":
                    for rp in self._extract_paths(cell_val):
                        group["path_values"][col["key"]].append(self._join_path(self.base_path, rp))
                elif not group["text_values"][col["key"]]:
                    group["text_values"][col["key"]] = self._format_text(cell_val)

        table_rows = []
        for group_key in group_order:
            group = groups[group_key]
            cells = [{
                "kind": "text",
                "text": group["desc"],
                "full_path": "",
                "exists": None,
            }]
            for col in data_columns:
                if col["kind"] == "path":
                    paths = group["path_values"][col["key"]]
                    full_path = paths[0] if paths else ""
                    cells.append({
                        "kind": "path",
                        "text": full_path,
                        "full_path": full_path,
                        "exists": os.path.exists(full_path) if full_path else None,
                    })
                else:
                    cells.append({
                        "kind": "text",
                        "text": group["text_values"][col["key"]],
                        "full_path": "",
                        "exists": None,
                    })
            table_rows.append({"cells": cells})

        return columns, table_rows

    @staticmethod
    def _build_columns(rows):
        columns = [{"key": "desc", "header": "描述", "kind": "text", "source_col": 0}]
        if len(rows) < 2:
            return columns

        header_row = rows[1]
        used_keys = {"desc"}
        for col_idx in range(1, len(header_row)):
            header = str(header_row[col_idx].value or "").strip() if header_row[col_idx].value else ""
            if not header:
                continue

            normalized = header.upper()
            if normalized in ("DX", "VK"):
                kind = "path"
                display_header = f"{normalized}路径"
                base_key = normalized.lower()
            else:
                kind = "text"
                display_header = header
                base_key = f"text_{col_idx}"

            key = base_key
            suffix = 2
            while key in used_keys:
                key = f"{base_key}_{suffix}"
                suffix += 1
            used_keys.add(key)

            columns.append({
                "key": key,
                "header": display_header,
                "kind": kind,
                "source_col": col_idx,
            })

        return columns

    @staticmethod
    def _row_has_content(row, columns):
        for col in columns:
            col_idx = col["source_col"]
            if col_idx < len(row) and row[col_idx].value not in (None, ""):
                return True
        return False

    def _extract_paths(self, cell_val):
        lines = [p.strip() for p in cell_val.replace("\r\n", "\n").split("\n") if p.strip()]
        result = []
        for line in lines:
            m = re.search(r'[：:]\s*([^\s：:]+[\\\/][^\s：:]*)', line)
            if m:
                result.append(m.group(1).strip())
            elif re.search(r'[\\\/]', line):
                result.append(line)
        return result

    def _join_path(self, base, rel):
        rel = rel.replace("/", "\\")
        if not base:
            return rel
        return os.path.normpath(os.path.join(base, rel))

    @staticmethod
    def _format_text(text):
        return "  ".join(part.strip() for part in text.replace("\r\n", "\n").split("\n") if part.strip())

    @staticmethod
    def _open_path(full_path):
        if not os.path.exists(full_path):
            messagebox.showinfo("提示", f"路径不存在：\n{full_path}")
            return

        if os.path.isfile(full_path):
            subprocess.Popen(f'explorer /select,"{full_path}"')
        elif os.path.isdir(full_path):
            os.startfile(full_path)
        else:
            messagebox.showinfo("提示", f"路径无法打开：\n{full_path}")


if __name__ == "__main__":
    app = App()
    app.mainloop()
