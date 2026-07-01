from __future__ import annotations

import threading
import traceback
from pathlib import Path
from tkinter import filedialog, messagebox
import tkinter.font as tkfont
import tkinter as tk

from wechat_add_stats import run


APP_TITLE = "企业微信添加统计"
BG = "#eef3f8"
PANEL = "#f8fbff"
PANEL_EDGE = "#d9e2ec"
TEXT = "#1f2937"
MUTED = "#6b7280"
BLUE = "#3578f6"
BLUE_DARK = "#1f5edb"
GREEN = "#0f9f6e"
RED = "#dc2626"


class RoundedPanel(tk.Canvas):
    def __init__(self, master, radius=24, bg=BG, fill=PANEL, outline=PANEL_EDGE, **kwargs):
        super().__init__(master, bg=bg, highlightthickness=0, bd=0, **kwargs)
        self.radius = radius
        self.fill = fill
        self.outline = outline
        self.inner = tk.Frame(self, bg=fill)
        self.window_id = self.create_window(0, 0, anchor="nw", window=self.inner)
        self.bind("<Configure>", self._draw)

    def _draw(self, event=None):
        width = self.winfo_width()
        height = self.winfo_height()
        radius = min(self.radius, width // 2, height // 2)
        self.delete("shape")
        self._round_rect(1, 1, width - 1, height - 1, radius, fill=self.fill, outline=self.outline, tags="shape")
        self.tag_lower("shape")
        padding = 22
        self.coords(self.window_id, padding, padding)
        self.itemconfigure(self.window_id, width=max(width - padding * 2, 1), height=max(height - padding * 2, 1))

    def _round_rect(self, x1, y1, x2, y2, radius, **kwargs):
        points = [
            x1 + radius,
            y1,
            x2 - radius,
            y1,
            x2,
            y1,
            x2,
            y1 + radius,
            x2,
            y2 - radius,
            x2,
            y2,
            x2 - radius,
            y2,
            x1 + radius,
            y2,
            x1,
            y2,
            x1,
            y2 - radius,
            x1,
            y1 + radius,
            x1,
            y1,
        ]
        return self.create_polygon(points, smooth=True, splinesteps=24, **kwargs)


class GlassButton(tk.Canvas):
    def __init__(self, master, text, command=None, variant="secondary", **kwargs):
        colors = {
            "primary": (BLUE, "#ffffff", BLUE_DARK),
            "secondary": ("#ffffff", TEXT, "#e9eef5"),
            "danger": ("#fff7f7", RED, "#ffe1e1"),
        }
        self.normal_bg, self.fg, self.active_bg = colors[variant]
        self.disabled_bg = "#d8e1eb"
        self.text = text
        self.command = command
        self.state = "normal"
        self.font = tkfont.Font(family="Microsoft YaHei UI", size=10, weight="bold")
        super().__init__(
            master,
            width=self._width_for(text),
            height=40,
            bg=PANEL,
            highlightthickness=0,
            cursor="hand2",
            **kwargs,
        )
        self.bind("<Configure>", self._draw)
        self.bind("<Enter>", lambda _event: self._draw(hover=True))
        self.bind("<Leave>", lambda _event: self._draw(hover=False))
        self.bind("<Button-1>", self._click)
        # 窗口首次绘制前字体度量偏小，容易把中文按钮文字裁掉；
        # 控件真正显示后再按真实字体宽度校正一次。
        self.after_idle(self._fit_width)

    # 左右各留足空白，避免中文加粗文字被按钮框截断。
    HPAD = 48

    def _width_for(self, text: str) -> int:
        return max(self.font.measure(text) + self.HPAD, 96)

    def _fit_width(self):
        try:
            self.config(width=self._width_for(self.text))
        except tk.TclError:
            pass

    def configure(self, cnf=None, **kwargs):
        if "text" in kwargs:
            self.text = kwargs.pop("text")
            self.config(width=self._width_for(self.text))
        if "state" in kwargs:
            self.state = kwargs.pop("state")
            self.config(cursor="arrow" if self.state == "disabled" else "hand2")
        result = super().configure(cnf, **kwargs) if cnf or kwargs else None
        self._draw()
        return result

    config = configure

    def _click(self, _event):
        if self.state != "disabled" and self.command:
            self.command()

    def _draw(self, event=None, hover=False):
        self.delete("all")
        width = self.winfo_width() or int(self["width"])
        height = self.winfo_height() or int(self["height"])
        fill = self.disabled_bg if self.state == "disabled" else (self.active_bg if hover else self.normal_bg)
        text_fill = "#ffffff" if self.normal_bg == BLUE else self.fg
        if self.state == "disabled":
            text_fill = "#7b8794"
        self._round_rect(1, 1, width - 1, height - 1, 18, fill=fill, outline="#dbe4ef")
        self.create_text(width / 2, height / 2, text=self.text, fill=text_fill, font=self.font)

    def _round_rect(self, x1, y1, x2, y2, radius, **kwargs):
        points = [
            x1 + radius,
            y1,
            x2 - radius,
            y1,
            x2,
            y1,
            x2,
            y1 + radius,
            x2,
            y2 - radius,
            x2,
            y2,
            x2 - radius,
            y2,
            x1 + radius,
            y2,
            x1,
            y2,
            x1,
            y2 - radius,
            x1,
            y1 + radius,
            x1,
            y1,
        ]
        return self.create_polygon(points, smooth=True, splinesteps=24, **kwargs)


class FilePicker(tk.Frame):
    def __init__(self, master, title: str, hint: str):
        super().__init__(master, bg=PANEL)
        self.path = tk.StringVar()

        top = tk.Frame(self, bg=PANEL)
        top.pack(fill="x")
        tk.Label(top, text=title, bg=PANEL, fg=TEXT, font=("Microsoft YaHei UI", 10, "bold")).pack(side="left")
        tk.Label(top, text=hint, bg=PANEL, fg=MUTED, font=("Microsoft YaHei UI", 9)).pack(side="left", padx=(10, 0))

        row = tk.Frame(self, bg=PANEL)
        row.pack(fill="x", pady=(8, 0))
        self.entry = tk.Entry(
            row,
            textvariable=self.path,
            relief="flat",
            bg="#edf3fa",
            fg=TEXT,
            insertbackground=TEXT,
            font=("Microsoft YaHei UI", 10),
        )
        self.entry.pack(side="left", fill="x", expand=True, ipady=10)
        GlassButton(row, "选择", command=self.choose_file).pack(side="left", padx=(10, 0))

    def choose_file(self):
        filename = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel 文件", "*.xlsx *.xlsm"), ("所有文件", "*.*")],
        )
        if filename:
            self.path.set(filename)


class StatsApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("920x760")
        self.minsize(880, 720)
        self.configure(bg=BG)

        # Tkinter 回调（如 <Configure> 画面板、按钮点击）里的异常默认只打到 stderr，
        # pythonw 下没有 stderr，就表现为"窗口闪一下消失"。这里改成写日志+弹窗。
        self.report_callback_exception = self._on_callback_error

        self.output_path = tk.StringVar()
        self.sheet_name = tk.StringVar(value="1日")
        self.status = tk.StringVar(value="请选择三份 Excel 文件，然后点击生成统计表。")
        self.last_output: Path | None = None
        self.running = False

        self._build()

    def _build(self):
        shell = tk.Frame(self, bg=BG)
        shell.pack(fill="both", expand=True, padx=32, pady=24)

        title_row = tk.Frame(shell, bg=BG)
        title_row.pack(fill="x", pady=(0, 18))
        tk.Label(
            title_row,
            text=APP_TITLE,
            bg=BG,
            fg=TEXT,
            font=("Microsoft YaHei UI", 24, "bold"),
        ).pack(anchor="w")
        tk.Label(
            title_row,
            text="订单详情 + 全部已添加 + 统计模板，一键生成当天添加情况",
            bg=BG,
            fg=MUTED,
            font=("Microsoft YaHei UI", 11),
        ).pack(anchor="w", pady=(6, 0))

        panel = RoundedPanel(shell, height=500)
        panel.pack(fill="both", expand=True)

        self.orders = FilePicker(panel.inner, "订单详情表", "ERP 当天导出的订单明细")
        self.orders.pack(fill="x", pady=(0, 16))
        self.added = FilePicker(panel.inner, "全部已添加表", "尘封 SCRM 导出的联系人")
        self.added.pack(fill="x", pady=(0, 16))
        self.template = FilePicker(panel.inner, "统计模板表", "成都&重庆企业微信添加统计")
        self.template.pack(fill="x", pady=(0, 16))

        options = tk.Frame(panel.inner, bg=PANEL)
        options.pack(fill="x", pady=(0, 18))

        left = tk.Frame(options, bg=PANEL)
        left.pack(side="left", fill="x", expand=True)
        sheet_title = tk.Frame(left, bg=PANEL)
        sheet_title.pack(anchor="w", fill="x")
        tk.Label(sheet_title, text="要更新的 sheet", bg=PANEL, fg=TEXT, font=("Microsoft YaHei UI", 10, "bold")).pack(side="left")
        tk.Label(sheet_title, text="模板里的标签页名；留空则更新第一个", bg=PANEL, fg=MUTED, font=("Microsoft YaHei UI", 9)).pack(side="left", padx=(8, 0))
        tk.Entry(
            left,
            textvariable=self.sheet_name,
            relief="flat",
            bg="#edf3fa",
            fg=TEXT,
            insertbackground=TEXT,
            font=("Microsoft YaHei UI", 10),
        ).pack(fill="x", ipady=10, pady=(8, 0))

        right = tk.Frame(options, bg=PANEL)
        right.pack(side="left", fill="x", expand=True, padx=(18, 0))
        tk.Label(right, text="输出文件", bg=PANEL, fg=TEXT, font=("Microsoft YaHei UI", 10, "bold")).pack(anchor="w")
        output_row = tk.Frame(right, bg=PANEL)
        output_row.pack(fill="x", pady=(8, 0))
        tk.Entry(
            output_row,
            textvariable=self.output_path,
            relief="flat",
            bg="#edf3fa",
            fg=TEXT,
            insertbackground=TEXT,
            font=("Microsoft YaHei UI", 10),
        ).pack(side="left", fill="x", expand=True, ipady=10)
        GlassButton(output_row, "另存为", command=self.choose_output).pack(side="left", padx=(10, 0))

        actions = tk.Frame(panel.inner, bg=PANEL)
        actions.pack(fill="x", pady=(6, 0))
        self.run_button = GlassButton(actions, "生成统计表", command=self.start_run, variant="primary")
        self.run_button.pack(side="left")
        GlassButton(actions, "清空", command=self.clear, variant="secondary").pack(side="left", padx=(12, 0))
        GlassButton(actions, "打开输出目录", command=self.open_output_folder, variant="secondary").pack(side="right")

        status_panel = RoundedPanel(shell, height=78, fill="#f6f9fd")
        status_panel.pack(fill="x", pady=(14, 0))
        self.status_label = tk.Label(
            status_panel.inner,
            textvariable=self.status,
            bg="#f6f9fd",
            fg=MUTED,
            justify="left",
            anchor="w",
            wraplength=740,
            font=("Microsoft YaHei UI", 10),
        )
        self.status_label.pack(fill="both", expand=True)

    def _on_callback_error(self, exc, val, tb):
        error = "".join(traceback.format_exception(exc, val, tb))
        _log_crash(error)

    def choose_output(self):
        filename = filedialog.asksaveasfilename(
            title="选择输出位置",
            defaultextension=".xlsx",
            filetypes=[("Excel 文件", "*.xlsx")],
        )
        if filename:
            self.output_path.set(filename)

    def clear(self):
        for picker in (self.orders, self.added, self.template):
            picker.path.set("")
        self.output_path.set("")
        self.sheet_name.set("1日")
        self.status.set("已清空。")
        self.last_output = None

    def start_run(self):
        if self.running:
            return
        paths = [self.orders.path.get().strip(), self.added.path.get().strip(), self.template.path.get().strip()]
        if not all(paths):
            messagebox.showwarning("缺少文件", "请先选择订单详情表、全部已添加表、统计模板表。")
            return

        self.running = True
        self.run_button.configure(state="disabled", text="生成中...")
        self.status.set("正在读取 Excel 并匹配客户，请稍等。")
        thread = threading.Thread(target=self._run_worker, args=paths, daemon=True)
        thread.start()

    def _run_worker(self, paths: list[str]):
        try:
            output = run(
                order_path=Path(paths[0]),
                added_path=Path(paths[1]),
                template_path=Path(paths[2]),
                output_path=Path(self.output_path.get().strip()) if self.output_path.get().strip() else None,
                sheet_name=self.sheet_name.get().strip() or None,
            )
            self.after(0, self._finish_success, output)
        except Exception as exc:
            error = f"{exc}\n\n{traceback.format_exc()}"
            self.after(0, self._finish_error, error)

    def _finish_success(self, output: Path):
        self.running = False
        self.last_output = output
        self.run_button.configure(state="normal", text="生成统计表")
        self.status_label.configure(fg=GREEN)
        self.status.set(f"已生成上级版：{output}\n只更新了原统计表的日期、应添加、实际添加、添加率、合格数、合格率，未新增任何 sheet。")
        messagebox.showinfo("生成完成", f"统计表已生成：\n{output}")

    def _finish_error(self, error: str):
        self.running = False
        self.run_button.configure(state="normal", text="生成统计表")
        self.status_label.configure(fg=RED)
        self.status.set("生成失败，请检查文件是否被 Excel 打开、字段是否完整，或把错误信息发给我。")
        messagebox.showerror("生成失败", error[:2500])

    def open_output_folder(self):
        folder = self.last_output.parent if self.last_output else Path.cwd() / "outputs"
        folder.mkdir(parents=True, exist_ok=True)
        try:
            import os

            os.startfile(folder)
        except Exception:
            messagebox.showinfo("输出目录", str(folder))


def _log_crash(error: str) -> None:
    """把启动/运行崩溃写到项目目录的 gui_error.log，方便排查双击没反应/闪退。"""
    try:
        log_path = Path(__file__).resolve().parent / "gui_error.log"
        with open(log_path, "w", encoding="utf-8") as fh:
            fh.write(error)
    except Exception:
        pass
    try:
        messagebox.showerror("启动失败", error[:2500])
    except Exception:
        pass


if __name__ == "__main__":
    try:
        app = StatsApp()
        app.mainloop()
    except Exception:
        _log_crash(traceback.format_exc())
        raise
