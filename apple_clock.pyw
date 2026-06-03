"""
Apple Desktop Clock — 苹果风格桌面时钟小组件
纯 Python + tkinter，无外部依赖，双击运行即可浮在桌面上。
"""
import tkinter as tk
import tkinter.font as tkfont
from datetime import datetime
import math
import sys
import os

# ============================================================
# 配色方案 — Apple 暗色风格
# ============================================================
COLORS = {
    "morning":  {"accent": "#ff9f0a", "bg": "#1c1c1e", "text": "#ffffff", "secondary": "#8e8e93"},
    "afternoon":{"accent": "#0a84ff", "bg": "#1c1c1e", "text": "#ffffff", "secondary": "#8e8e93"},
    "evening":  {"accent": "#ff375f", "bg": "#1c1c1e", "text": "#ffffff", "secondary": "#8e8e93"},
    "night":    {"accent": "#5e5ce6", "bg": "#1c1c1e", "text": "#ffffff", "secondary": "#8e8e93"},
}

# ============================================================
# 工具函数
# ============================================================
def get_time_period(hour=None):
    if hour is None:
        hour = datetime.now().hour
    if 6 <= hour < 12:   return "morning"
    elif 12 <= hour < 17: return "afternoon"
    elif 17 <= hour < 20: return "evening"
    else:                 return "night"

def resource_path(relative_path):
    """打包后获取资源路径"""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# ============================================================
# 右键菜单
# ============================================================
class ClockMenu(tk.Menu):
    def __init__(self, master, clock):
        super().__init__(master, tearoff=0)
        self.clock = clock

        self.format_var = tk.BooleanVar(value=clock.is_24h)
        self.seconds_var = tk.BooleanVar(value=clock.show_seconds)
        self.topmost_var = tk.BooleanVar(value=clock.always_on_top)

        self.add_checkbutton(label="24 小时制", variable=self.format_var,
                             command=self.toggle_format)
        self.add_checkbutton(label="显示秒数", variable=self.seconds_var,
                             command=self.toggle_seconds)
        self.add_separator()
        self.add_checkbutton(label="始终置顶", variable=self.topmost_var,
                             command=self.toggle_topmost)
        self.add_separator()
        self.add_command(label="退出时钟", command=self.clock.quit)

    def toggle_format(self):
        self.clock.set_format(self.format_var.get())

    def toggle_seconds(self):
        self.clock.show_seconds = self.seconds_var.get()
        self.clock.resize_window()

    def toggle_topmost(self):
        self.clock.always_on_top = self.topmost_var.get()
        self.clock.root.attributes('-topmost', self.clock.always_on_top)

# ============================================================
# 时钟主类
# ============================================================
class AppleDesktopClock:
    def __init__(self):
        self.is_24h = False
        self.show_seconds = True
        self.always_on_top = True
        self.drag_x = 0
        self.drag_y = 0
        self._after_id = None
        self._blink_state = True

        # 当前窗口尺寸（会随秒显/隐变化）
        self.win_w = 340
        self.win_h = 220

        self.build_window()
        self.build_canvas()
        self.bind_events()
        self.update()

    # ---- 窗口构建 ----
    def build_window(self):
        self.root = tk.Tk()
        self.root.title("Apple Clock")
        self.root.overrideredirect(True)          # 无边框
        self.root.attributes('-topmost', True)     # 始终置顶
        self.root.attributes('-alpha', 0.93)       # 微透明
        self.root.configure(bg='#1c1c1e')

        # 初始位置：屏幕右上角
        sw = self.root.winfo_screenwidth()
        self.root.geometry(f"{self.win_w}x{self.win_h}+{sw - self.win_w - 40}+40")

        # 圆角窗口（Windows 11 支持，Win10 部分支持）
        try:
            from ctypes import windll
            hwnd = windll.user32.GetParent(self.root.winfo_id())
            # DWM 圆角
            DWMWA_WINDOW_CORNER_PREFERENCE = 33
            DWMWCP_ROUND = 2
            windll.dwmapi.DwmSetWindowAttribute(
                hwnd, DWMWA_WINDOW_CORNER_PREFERENCE,
                DWMWCP_ROUND, 4)
        except Exception:
            pass

    def resize_window(self):
        """根据是否显示秒数调整窗口宽度"""
        if self.show_seconds:
            self.win_w = 340
        else:
            self.win_w = 260
        self.root.geometry(f"{self.win_w}x{self.win_h}")
        self.redraw_background()

    def build_canvas(self):
        self.canvas = tk.Canvas(
            self.root,
            width=self.win_w, height=self.win_h,
            bg='#1c1c1e', highlightthickness=0,
            cursor='fleur'
        )
        self.canvas.pack(fill='both', expand=True)

    # ---- 事件绑定 ----
    def bind_events(self):
        # 拖拽移动
        self.canvas.bind('<ButtonPress-1>', self.on_drag_start)
        self.canvas.bind('<B1-Motion>', self.on_drag_move)
        # 右键菜单
        self.canvas.bind('<Button-3>', self.on_right_click)
        # 双击切换 12/24
        self.canvas.bind('<Double-Button-1>', lambda e: self.set_format(not self.is_24h))
        # 滚轮调整透明度
        self.canvas.bind('<MouseWheel>', self.on_scroll)
        # 键盘
        self.root.bind('<Escape>', lambda e: self.quit())
        self.root.bind('<Key-f>', lambda e: self.set_format(not self.is_24h))
        self.root.bind('<Key-s>', lambda e: self.toggle_seconds_key())

    def on_drag_start(self, event):
        self.drag_x = event.x
        self.drag_y = event.y

    def on_drag_move(self, event):
        x = self.root.winfo_x() + event.x - self.drag_x
        y = self.root.winfo_y() + event.y - self.drag_y
        self.root.geometry(f"+{x}+{y}")

    def on_right_click(self, event):
        menu = ClockMenu(self.root, self)
        menu.tk_popup(event.x_root, event.y_root)

    def on_scroll(self, event):
        """滚轮调整透明度"""
        current = self.root.attributes('-alpha')
        delta = 0.05 if event.delta > 0 else -0.05
        new_alpha = max(0.3, min(1.0, current + delta))
        self.root.attributes('-alpha', new_alpha)

    def toggle_seconds_key(self):
        self.show_seconds = not self.show_seconds
        self.resize_window()

    # ---- 设置方法 ----
    def set_format(self, is_24h):
        self.is_24h = is_24h

    # ---- 背景绘制 ----
    def redraw_background(self):
        """绘制 Apple 风格圆角背景"""
        self.canvas.delete("bg")
        w, h = self.win_w, self.win_h
        r = 20  # 圆角半径

        # 主体背景
        self.create_rounded_rect(
            0, 0, w, h, r,
            fill='#1c1c1e', outline='#3a3a3c', width=1, tags="bg"
        )

    def create_rounded_rect(self, x1, y1, x2, y2, r, **kwargs):
        """绘制圆角矩形"""
        points = [
            x1 + r, y1,
            x2 - r, y1,
            x2, y1,
            x2, y1 + r,
            x2, y2 - r,
            x2, y2,
            x2 - r, y2,
            x1 + r, y2,
            x1, y2,
            x1, y2 - r,
            x1, y1 + r,
            x1, y1,
        ]
        return self.canvas.create_polygon(points, smooth=True, **kwargs)

    # ---- 主更新循环 ----
    def update(self):
        now = datetime.now()
        h, m, s = now.hour, now.minute, now.second

        # 获取当前时段颜色
        period = get_time_period(h)
        colors = COLORS[period]
        accent = colors["accent"]
        text_c = colors["text"]
        secondary = colors["secondary"]

        # 12/24 格式
        if self.is_24h:
            display_hour = h
        else:
            display_hour = h % 12
            if display_hour == 0:
                display_hour = 12

        time_str = f"{display_hour:02d}:{m:02d}"
        if self.show_seconds:
            time_str += f":{s:02d}"

        # 日期字符串（中文）
        weekdays = ['周一', '周二', '周三', '周四', '周五', '周六', '周日']
        date_str = f"{now.month}月{now.day}日 {weekdays[now.weekday()]}"

        # 清除画布并重绘
        self.canvas.delete("all")
        self.redraw_background()

        w, h = self.win_w, self.win_h

        # ---- 日期文字 ----
        self.canvas.create_text(
            w // 2, 34,
            text=date_str,
            fill=secondary,
            font=("Microsoft YaHei UI", 12, "normal"),
            tags="ui"
        )

        # ---- 时间文字 ----
        # 根据秒显隐调整字号
        time_size = 52 if self.show_seconds else 60

        # 优先使用 Light 字重（Apple 风格），回退到常规
        if self._has_font("Segoe UI Variable Display Light"):
            time_font = ("Segoe UI Variable Display Light", time_size)
        elif self._has_font("Segoe UI Variable Display"):
            time_font = ("Segoe UI Variable Display", time_size)
        elif self._has_font("Segoe UI Light"):
            time_font = ("Segoe UI Light", time_size)
        else:
            time_font = ("Segoe UI", time_size)

        self.canvas.create_text(
            w // 2, h // 2 + 5,
            text=time_str,
            fill=text_c,
            font=time_font,
            tags="time"
        )

        # ---- 冒号闪烁 ----
        # 无额外处理：tkinter 重绘整个文本即可

        # ---- 秒数进度条 ----
        bar_w = w - 80
        bar_h = 3
        bar_x = 40
        bar_y = h - 32

        # 背景
        self.canvas.create_rectangle(
            bar_x, bar_y, bar_x + bar_w, bar_y + bar_h,
            fill='#3a3a3c', outline='', tags="progress"
        )
        # 进度
        progress = s / 60
        self.canvas.create_rectangle(
            bar_x, bar_y, bar_x + bar_w * progress, bar_y + bar_h,
            fill=accent, outline='', tags="progress"
        )
        # 圆点
        dot_r = 5
        dot_x = bar_x + bar_w * progress
        dot_y = bar_y + bar_h / 2
        self.canvas.create_oval(
            dot_x - dot_r, dot_y - dot_r,
            dot_x + dot_r, dot_y + dot_r,
            fill=accent, outline='', tags="progress"
        )

        # ---- 12/24 指示器 ----
        label = "24h" if self.is_24h else "12h"
        self.canvas.create_text(
            w - 36, 34,
            text=label,
            fill=secondary,
            font=("Microsoft YaHei UI", 9, "normal"),
            tags="ui"
        )

        # 计划下一次更新
        delay = 1000 - datetime.now().microsecond / 1000
        self._after_id = self.root.after(int(delay), self.update)

    def _has_font(self, name):
        """检查系统是否有某字体"""
        try:
            tkfont.Font(family=name, size=10)
            return True
        except Exception:
            return False

    def quit(self):
        if self._after_id:
            self.root.after_cancel(self._after_id)
        self.root.destroy()

    def run(self):
        self.root.mainloop()

# ============================================================
# 启动入口
# ============================================================
if __name__ == "__main__":
    clock = AppleDesktopClock()
    clock.run()
