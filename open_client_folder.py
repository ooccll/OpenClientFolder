import json
import os
import re
import subprocess
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import openpyxl

if getattr(sys, 'frozen', False):
    _APP_DIR = os.path.dirname(sys.executable)
else:
    _APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(_APP_DIR, "config.json")


class ToolTip:
    def __init__(self, treeview, text_func):
        self.treeview = treeview
        self.text_func = text_func
        self.tip_window = None
        self._current_row = None
        treeview.bind("<Motion>", self._on_motion)
        treeview.bind("<Leave>", self._on_leave)
        treeview.bind("<ButtonPress-1>", self._on_click)

    def _on_motion(self, event):
        row_id = self.treeview.identify_row(event.y)
        if row_id == self._current_row:
            return  # 同一行，不重新显示
        self._hide(None)
        if row_id:
            text = self.text_func(row_id)
            if text:
                self._show(event, text, row_id)
            else:
                self._current_row = None
        else:
            self._current_row = None

    def _on_leave(self, _event):
        self._hide(None)
        self._current_row = None

    def _on_click(self, event):
        row_id = self.treeview.identify_row(event.y)
        if row_id:
            text = self.text_func(row_id)
            if text:
                self._hide(None)
                self._show(event, text, row_id)
                return
        self._hide(None)
        self._current_row = None

    def _show(self, event, text, row_id):
        root = self.treeview.winfo_toplevel()
        rx = root.winfo_rootx()
        ry = root.winfo_rooty()
        rw = root.winfo_width()
        rh = root.winfo_height()
        x = rx + rw - 410
        y = ry + rh
        self.tip_window = tw = tk.Toplevel(self.treeview)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tw.attributes("-topmost", True)
        lbl = tk.Label(
            tw, text=text, justify=tk.LEFT, background="#ffffe0",
            relief=tk.SOLID, borderwidth=1, font=("Microsoft YaHei UI", 12),
            padx=6, pady=4, wraplength=400,
        )
        lbl.pack()
        self._current_row = row_id

    def _hide(self, _event):
        if self.tip_window:
            self.tip_window.destroy()
            self.tip_window = None


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("路径查看器 - xlsx路径解析与打开")
        self.minsize(800, 400)

        self.base_path = ""
        self.tooltip_data = {}
        self.path_data = []

        self._build_ui()
        self._load_config()

        # 屏幕居中
        self.update_idletasks()
        w, h = 1800, 500
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        top = ttk.Frame(self, padding=6)
        top.pack(fill=tk.X)

        ttk.Label(top, text="xlsx文件：").pack(side=tk.LEFT)
        self.path_var = tk.StringVar(value="")
        self.entry = ttk.Entry(top, textvariable=self.path_var, width=70)
        self.entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        ttk.Button(top, text="浏览...", command=self._browse).pack(side=tk.LEFT, padx=2)
        ttk.Button(top, text="加载", command=self._load).pack(side=tk.LEFT, padx=2)

        style = ttk.Style()
        style.configure("Treeview", font=("Microsoft YaHei UI", 12), rowheight=30)
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 12, "bold"))

        cols = ("desc", "dx_path", "vk_path", "dx_status", "vk_status")
        self.tree = ttk.Treeview(self, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("desc", text="描述")
        self.tree.heading("dx_path", text="DX路径")
        self.tree.heading("vk_path", text="VK路径")
        self.tree.heading("dx_status", text="DX状态")
        self.tree.heading("vk_status", text="VK状态")
        self.tree.column("desc", width=120, minwidth=80, stretch=False)
        self.tree.column("dx_path", width=400, minwidth=150)
        self.tree.column("vk_path", width=400, minwidth=150)
        self.tree.column("dx_status", width=70, minwidth=60, anchor=tk.CENTER, stretch=False)
        self.tree.column("vk_status", width=70, minwidth=60, anchor=tk.CENTER, stretch=False)

        self.tree.tag_configure("exists", foreground="#228B22")
        self.tree.tag_configure("notexist", foreground="#CC0000")
        self.tree.tag_configure("exists_odd", foreground="#228B22", background="#F5F5F5")
        self.tree.tag_configure("notexist_odd", foreground="#CC0000", background="#F5F5F5")
        self.tree.tag_configure("mixed", foreground="#228B22")
        self.tree.tag_configure("mixed_odd", foreground="#228B22", background="#F5F5F5")
        self.tree.tag_configure("mixed_notexist", foreground="#CC0000")
        self.tree.tag_configure("mixed_notexist_odd", foreground="#CC0000", background="#F5F5F5")

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=6, pady=6)

        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Return>", self._on_double_click)
        self.bind("<Configure>", self._on_resize)

        self.tooltip = ToolTip(self.tree, self._get_tooltip_text)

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

        for item in self.tree.get_children():
            self.tree.delete(item)
        self.tooltip_data.clear()
        self.path_data.clear()

        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column, values_only=False))

        self.base_path = ""
        if rows:
            a1_val = str(rows[0][0].value or "")
            m = re.search(r'([A-Za-z]:\\[^\s：:]*)', a1_val)
            if m:
                self.base_path = m.group(1).rstrip("\\") + "\\"

        # 按描述分组，收集每组的DX和VK完整路径列表
        groups = {}  # desc -> {"dx_paths": [...], "vk_paths": [...], "note": str}
        group_order = []
        for row_idx in range(2, len(rows)):
            row = rows[row_idx]
            desc = str(row[0].value or "").strip() if row[0].value else ""
            if not desc and not any(c.value for c in row[1:]):
                continue

            note = str(row[3].value or "").strip() if len(row) > 3 and row[3].value else ""

            if desc not in groups:
                groups[desc] = {"dx_paths": [], "vk_paths": [], "note": note}
                group_order.append(desc)

            for col_idx, type_name in [(1, "dx_paths"), (2, "vk_paths")]:
                if col_idx >= len(row):
                    continue
                cell_val = str(row[col_idx].value or "").strip() if row[col_idx].value else ""
                if not cell_val:
                    continue
                rel_paths = self._extract_paths(cell_val)
                for rp in rel_paths:
                    full_path = self._join_path(self.base_path, rp)
                    groups[desc][type_name].append(full_path)

        # 按分组插入行
        for idx, desc in enumerate(group_order):
            g = groups[desc]
            is_odd = (idx % 2 == 1)

            dx_paths = g["dx_paths"]
            vk_paths = g["vk_paths"]
            note = g["note"]

            # 取第一个路径用于显示（截断），其余忽略
            dx_display = self._truncate_path(dx_paths[0]) if dx_paths else ""
            vk_display = self._truncate_path(vk_paths[0]) if vk_paths else ""

            dx_exists = os.path.exists(dx_paths[0]) if dx_paths else False
            vk_exists = os.path.exists(vk_paths[0]) if vk_paths else False

            dx_status = "存在" if dx_exists else ("不存在" if dx_paths else "")
            vk_status = "存在" if vk_exists else ("不存在" if vk_paths else "")

            # 确定行标签颜色
            if dx_paths and vk_paths:
                if dx_exists and vk_exists:
                    tag = "exists_odd" if is_odd else "exists"
                elif not dx_exists and not vk_exists:
                    tag = "notexist_odd" if is_odd else "notexist"
                else:
                    tag = "mixed_odd" if is_odd else "mixed"
            elif dx_paths:
                tag = "exists_odd" if is_odd and dx_exists else ("exists" if dx_exists else ("notexist_odd" if is_odd else "notexist"))
            elif vk_paths:
                tag = "exists_odd" if is_odd and vk_exists else ("exists" if vk_exists else ("notexist_odd" if is_odd else "notexist"))
            else:
                continue

            iid = self.tree.insert("", tk.END, values=(
                desc, dx_display, vk_display, dx_status, vk_status
            ), tags=(tag,))

            # tooltip 显示完整路径 + 备注
            tooltip_parts = []
            if dx_paths:
                tooltip_parts.append("DX: " + dx_paths[0])
            if vk_paths:
                tooltip_parts.append("VK: " + vk_paths[0])
            if note:
                tooltip_parts.append("备注: " + note)
            self.tooltip_data[iid] = "\n".join(tooltip_parts) if tooltip_parts else note

            # 记录完整路径用于双击
            self.path_data.append({
                "iid": iid,
                "dx_path": dx_paths[0] if dx_paths else "",
                "vk_path": vk_paths[0] if vk_paths else "",
            })

        wb.close()
        self._save_config()
        self._fit_desc_width()

    def _fit_desc_width(self):
        """根据内容自动调整描述列宽度，确保所有文字显示完整"""
        font = ("Microsoft YaHei UI", 12)
        tmp = tk.Label(self, font=font)
        max_w = 60  # 最小宽度
        for item in self.tree.get_children():
            vals = self.tree.item(item, "values")
            text = vals[0] if vals else ""
            if text:
                w = tmp.winfo_reqwidth()
                tmp.config(text=text)
                w = tmp.winfo_reqwidth()
                if w > max_w:
                    max_w = w
        tmp.destroy()
        self._desc_width = max_w + 20  # 加 padding
        self.tree.column("desc", width=self._desc_width)
        self._on_resize()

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
    def _truncate_path(path, max_chars=120):
        """超长路径才截断，保留尾部，tooltip仍显示完整路径"""
        if not path or len(path) <= max_chars:
            return path
        return "……" + path[-(max_chars - 1):]

    def _get_tooltip_text(self, row_id):
        return self.tooltip_data.get(row_id, "")

    def _on_resize(self, _event=None):
        """窗口大小变化时，让dx_path和vk_path列平分剩余宽度"""
        total = self.tree.winfo_width()
        if total < 100:
            return
        desc_w = getattr(self, "_desc_width", 140)
        fixed = desc_w + 70 + 70 + 10  # desc + dx_status + vk_status + padding
        remaining = max(total - fixed, 300)
        half = remaining // 2
        self.tree.column("dx_path", width=half)
        self.tree.column("vk_path", width=remaining - half)

    def _on_double_click(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]

        # 根据点击的列判断打开DX还是VK路径
        col = self.tree.identify_column(event.x)  # e.g. "#2"
        col_idx = int(col.replace("#", "")) - 1  # 0-based

        # 找到对应的path_data条目
        path_entry = None
        for entry in self.path_data:
            if entry["iid"] == iid:
                path_entry = entry
                break

        if not path_entry:
            return

        # 列索引: 0=desc, 1=dx_path, 2=vk_path, 3=dx_status, 4=vk_status
        if col_idx == 1:
            full_path = path_entry["dx_path"]
        elif col_idx == 2:
            full_path = path_entry["vk_path"]
        else:
            # 双击描述或状态列，优先打开DX，没有则VK
            full_path = path_entry["dx_path"] or path_entry["vk_path"]

        if not full_path:
            return

        if os.path.isfile(full_path):
            subprocess.Popen(f'explorer /select,"{full_path}"')
        elif os.path.isdir(full_path):
            os.startfile(full_path)
        else:
            parent = os.path.dirname(full_path)
            depth = 0
            while parent and not os.path.isdir(parent) and depth < 10:
                parent = os.path.dirname(parent)
                depth += 1
            if os.path.isdir(parent):
                os.startfile(parent)
            else:
                messagebox.showinfo("提示", f"路径不存在，也无法找到上级目录：\n{full_path}")


if __name__ == "__main__":
    app = App()
    app.mainloop()
