import ctypes
import random
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pyautogui
import pyperclip
import win32api
import win32con
import win32gui

# 解决高分屏(DPI)下坐标抓取偏移的问题
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass


class MultiWindowSenderApp:

    def __init__(self, root):
        self.root = root
        self.root.title("多窗口单页管理 & 话术进度监控群发助手")
        self.root.geometry("980x720")
        self.root.resizable(True, True)

        self.is_running = False
        self.is_picking = False
        self.txt_lines = []
        self.targets = []  # 每项: {hwnd, title, x, y, mode}

        # 进度状态（0-based）
        self.saved_line_idx = 0
        self.saved_win_idx = 0
        self.saved_loop_idx = 0

        self._build_ui()

    def _build_ui(self):
        # ================= 1. 顶部：窗口与坐标抓取区 =================
        frame_grab = ttk.LabelFrame(
            self.root, text="1. 抓取窗口句柄 & 坐标（添加后每个窗口单开一页）", padding=8
        )
        frame_grab.pack(fill="x", padx=10, pady=(8, 4))

        btn_pick = ttk.Button(
            frame_grab,
            text="🎯 拾取窗口与坐标 (点击后3秒内移到目标输入框)",
            command=self.start_pick_countdown,
        )
        btn_pick.grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 6))

        self.lbl_status_pick = ttk.Label(
            frame_grab,
            text="提示：将鼠标停留在目标窗口的输入框位置",
            foreground="gray",
        )
        self.lbl_status_pick.grid(
            row=0, column=4, columnspan=4, sticky="w", padx=10
        )

        ttk.Label(frame_grab, text="句柄(HWND):").grid(row=1, column=0, sticky="e")
        self.var_hwnd = tk.StringVar()
        ttk.Entry(frame_grab, textvariable=self.var_hwnd, width=12).grid(
            row=1, column=1, padx=4
        )

        ttk.Label(frame_grab, text="窗口标题:").grid(row=1, column=2, sticky="e")
        self.var_title = tk.StringVar()
        ttk.Entry(frame_grab, textvariable=self.var_title, width=24).grid(
            row=1, column=3, padx=4
        )

        ttk.Label(frame_grab, text="X:").grid(row=1, column=4, sticky="e")
        self.var_x = tk.StringVar(value="0")
        ttk.Entry(frame_grab, textvariable=self.var_x, width=7).grid(
            row=1, column=5, padx=2
        )

        ttk.Label(frame_grab, text="Y:").grid(row=1, column=6, sticky="e")
        self.var_y = tk.StringVar(value="0")
        ttk.Entry(frame_grab, textvariable=self.var_y, width=7).grid(
            row=1, column=7, padx=2
        )

        self.var_coord_mode = tk.StringVar(value="client")
        ttk.Radiobutton(
            frame_grab,
            text="客户区坐标(推荐)",
            variable=self.var_coord_mode,
            value="client",
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=4)
        ttk.Radiobutton(
            frame_grab,
            text="屏幕绝对坐标",
            variable=self.var_coord_mode,
            value="screen",
        ).grid(row=2, column=2, columnspan=2, sticky="w", pady=4)

        ttk.Button(
            frame_grab,
            text="➕ 添加并单开一页",
            command=self.add_target_to_list,
        ).grid(row=2, column=4, columnspan=4, sticky="e", pady=4)

        # ================= 2. 中部：左侧单页窗口区 + 右侧方形话术监控区 =================
        frame_middle = ttk.Frame(self.root)
        frame_middle.pack(fill="both", expand=True, padx=10, pady=4)

        # 左侧：每个窗口单独一页（Notebook）
        frame_tabs = ttk.LabelFrame(
            frame_middle, text="2. 已抓取窗口单页区（点 ✕ 可随时取消该窗口）", padding=8
        )
        frame_tabs.pack(side="left", fill="both", expand=True, padx=(0, 6))

        top_tabs_bar = ttk.Frame(frame_tabs)
        top_tabs_bar.pack(fill="x", pady=(0, 4))

        self.lbl_tab_count = ttk.Label(
            top_tabs_bar, text="当前已添加 0 个窗口页面", foreground="#444444"
        )
        self.lbl_tab_count.pack(side="left")

        ttk.Button(
            top_tabs_bar, text="✕ 关闭当前页窗口", command=self.close_current_tab
        ).pack(side="right", padx=2)
        ttk.Button(
            top_tabs_bar, text="清空全部窗口", command=self.clear_targets
        ).pack(side="right", padx=4)

        self.notebook = ttk.Notebook(frame_tabs)
        self.notebook.pack(fill="both", expand=True)

        self.lbl_empty_hint = ttk.Label(
            self.notebook,
            text="暂无窗口页面\n请先在上方抓取窗口句柄与坐标，点击“➕ 添加并单开一页”",
            anchor="center",
            justify="center",
            foreground="gray",
        )
        self.notebook.add(self.lbl_empty_hint, text="未添加窗口")

        # 右侧：小正方形话术区域（显示话术列表 + 发到哪一条）
        frame_script_box = ttk.LabelFrame(
            frame_middle, text="话术区域与发送进度", padding=8, width=320
        )
        frame_script_box.pack(side="right", fill="y")
        frame_script_box.pack_propagate(False)

        self.lbl_script_progress = ttk.Label(
            frame_script_box,
            text="进度：尚未开始（共 0 条）",
            foreground="#0055aa",
            font=("Microsoft YaHei UI", 9, "bold"),
        )
        self.lbl_script_progress.pack(anchor="w", pady=(0, 4))

        self.lbl_current_line_box = tk.Label(
            frame_script_box,
            text="当前/刚发：无",
            anchor="w",
            justify="left",
            wraplength=290,
            bg="#f4f6f9",
            fg="#222222",
            relief="solid",
            bd=1,
            padx=6,
            pady=6,
        )
        self.lbl_current_line_box.pack(fill="x", pady=(0, 6))

        square_holder = tk.Frame(
            frame_script_box, width=296, height=220, relief="groove", bd=1
        )
        square_holder.pack(fill="both", expand=True)
        square_holder.pack_propagate(False)

        self.listbox_lines = tk.Listbox(
            square_holder,
            font=("Microsoft YaHei UI", 9),
            selectmode=tk.SINGLE,
            activestyle="none",
        )
        self.listbox_lines.pack(side="left", fill="both", expand=True)
        self.listbox_lines.bind("<<ListboxSelect>>", self.on_listbox_select)

        sb_lines = ttk.Scrollbar(
            square_holder, orient="vertical", command=self.listbox_lines.yview
        )
        self.listbox_lines.configure(yscrollcommand=sb_lines.set)
        sb_lines.pack(side="right", fill="y")

        ttk.Label(
            frame_script_box,
            text="提示：点选某一行可快速设为起始行号",
            foreground="gray",
            font=("Microsoft YaHei UI", 8),
        ).pack(anchor="w", pady=(4, 0))

        # ================= 3. 下部：TXT 导入、起点选择与发送设置 =================
        frame_txt = ttk.LabelFrame(
            self.root, text="3. 导入 TXT、起点选择与发送设置", padding=8
        )
        frame_txt.pack(fill="x", padx=10, pady=4)

        ttk.Button(frame_txt, text="📂 导入 TXT 文件", command=self.load_txt).grid(
            row=0, column=0, sticky="w"
        )
        self.lbl_txt_info = ttk.Label(
            frame_txt, text="未加载文件 (按行分割，每行一条话术)"
        )
        self.lbl_txt_info.grid(row=0, column=1, columnspan=5, sticky="w", padx=8)

        # 明确选择：从头开始 或 从现在暂停的位置开始
        ttk.Label(frame_txt, text="开始方式:").grid(row=1, column=0, sticky="e", pady=5)
        self.var_start_mode = tk.StringVar(value="from_start")
        ttk.Radiobutton(
            frame_txt,
            text="从头开始 (第1行)",
            variable=self.var_start_mode,
            value="from_start",
        ).grid(row=1, column=1, sticky="w")
        ttk.Radiobutton(
            frame_txt,
            text="从现在暂停的位置开始",
            variable=self.var_start_mode,
            value="from_paused",
        ).grid(row=1, column=2, sticky="w")

        ttk.Label(frame_txt, text="或指定行号:").grid(row=1, column=3, sticky="e")
        self.var_start_line = tk.StringVar(value="1")
        ttk.Entry(frame_txt, textvariable=self.var_start_line, width=6).grid(
            row=1, column=4, sticky="w", padx=2
        )
        self.lbl_pause_mark = ttk.Label(
            frame_txt, text="暂停记录: 第1行", foreground="#666666"
        )
        self.lbl_pause_mark.grid(row=1, column=5, sticky="w", padx=6)

        ttk.Label(frame_txt, text="发送间隔(秒):").grid(row=2, column=0, sticky="e", pady=5)
        self.var_interval_min = tk.StringVar(value="1.0")
        ttk.Entry(frame_txt, textvariable=self.var_interval_min, width=6).grid(
            row=2, column=1, sticky="w", padx=2
        )
        ttk.Label(frame_txt, text="至").grid(row=2, column=2, sticky="w")
        self.var_interval_max = tk.StringVar(value="2.5")
        ttk.Entry(frame_txt, textvariable=self.var_interval_max, width=6).grid(
            row=2, column=3, sticky="w", padx=2
        )

        ttk.Label(frame_txt, text="循环轮数:").grid(row=2, column=4, sticky="e")
        self.var_loops = tk.StringVar(value="1")
        ttk.Entry(frame_txt, textvariable=self.var_loops, width=6).grid(
            row=2, column=5, sticky="w", padx=2
        )

        # 分配模式（已补回）
        ttk.Label(frame_txt, text="分配模式:").grid(row=3, column=0, sticky="e", pady=4)
        self.var_send_mode = tk.StringVar(value="rotate_line")
        ttk.Radiobutton(
            frame_txt,
            text="轮流发不同句 (1句→窗1, 2句→窗2)",
            variable=self.var_send_mode,
            value="rotate_line",
        ).grid(row=3, column=1, columnspan=2, sticky="w")
        ttk.Radiobutton(
            frame_txt,
            text="同句发遍所有窗 (1句→窗1, 1句→窗2)",
            variable=self.var_send_mode,
            value="same_line_all_win",
        ).grid(row=3, column=3, columnspan=3, sticky="w")

        # 发送方式
        ttk.Label(frame_txt, text="发送方式:").grid(row=4, column=0, sticky="e", pady=4)
        self.var_exec_mode = tk.StringVar(value="background")
        ttk.Radiobutton(
            frame_txt,
            text="后台静默发 (不抢鼠标/不切窗口，推荐)",
            variable=self.var_exec_mode,
            value="background",
        ).grid(row=4, column=1, columnspan=2, sticky="w")
        ttk.Radiobutton(
            frame_txt,
            text="前台点击+粘贴 (兼容网页/特殊窗口)",
            variable=self.var_exec_mode,
            value="foreground",
        ).grid(row=4, column=3, columnspan=3, sticky="w")

        self.var_press_enter = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            frame_txt,
            text="发送后自动按 Enter 回车",
            variable=self.var_press_enter,
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(4, 0))

        self.var_random_line = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frame_txt,
            text="打乱 TXT 句序后再轮流发 (仅从头开始时生效)",
            variable=self.var_random_line,
        ).grid(row=5, column=2, columnspan=3, sticky="w", pady=(4, 0))

        # ================= 4. 底部：运行控制 =================
        frame_ctrl = ttk.Frame(self.root, padding=(10, 6, 10, 10))
        frame_ctrl.pack(fill="x")

        self.btn_start = ttk.Button(
            frame_ctrl, text="▶ 开始发送", command=self.start_sending
        )
        self.btn_start.pack(side="left", ipadx=16, ipady=5)

        self.btn_stop = ttk.Button(
            frame_ctrl,
            text="⏸ 暂停发送",
            command=self.stop_sending,
            state="disabled",
        )
        self.btn_stop.pack(side="left", padx=10, ipadx=12, ipady=5)

        ttk.Button(
            frame_ctrl, text="重置为从头开始", command=self.reset_to_start
        ).pack(side="left", padx=4, ipady=5)

        self.lbl_run_status = ttk.Label(
            frame_ctrl, text="状态：就绪", foreground="blue"
        )
        self.lbl_run_status.pack(side="right")

    # ---------------- 单页窗口管理 ----------------
    def _rebuild_window_tabs(self):
        for tab_id in self.notebook.tabs():
            self.notebook.forget(tab_id)

        if not self.targets:
            self.notebook.add(self.lbl_empty_hint, text="未添加窗口")
            self.lbl_tab_count.config(text="当前已添加 0 个窗口页面")
            self.saved_win_idx = 0
            return

        self.lbl_tab_count.config(text=f"当前已添加 {len(self.targets)} 个窗口页面")
        for idx, t in enumerate(self.targets):
            page = ttk.Frame(self.notebook, padding=12)
            mode_text = "客户区坐标 (随窗口移动)" if t["mode"] == "client" else "屏幕绝对坐标"
            tab_title = f"#{idx + 1} {t['title'][:10]} ✕"
            self.notebook.add(page, text=tab_title)

            header_row = ttk.Frame(page)
            header_row.pack(fill="x", pady=(0, 8))
            ttk.Label(
                header_row,
                text=f"轮次第 {idx + 1} 顺位窗口",
                font=("Microsoft YaHei UI", 10, "bold"),
            ).pack(side="left")

            ttk.Button(
                header_row,
                text="✕ 取消并关闭此窗口页",
                command=lambda i=idx: self.remove_target_by_index(i),
            ).pack(side="right")

            info_grid = ttk.Frame(page)
            info_grid.pack(fill="x", pady=4)

            ttk.Label(info_grid, text="窗口句柄 (HWND):").grid(row=0, column=0, sticky="w", pady=3)
            ttk.Label(info_grid, text=str(t["hwnd"])).grid(row=0, column=1, sticky="w", padx=8)

            ttk.Label(info_grid, text="窗口标题:").grid(row=1, column=0, sticky="w", pady=3)
            ttk.Label(info_grid, text=t["title"], wraplength=360).grid(row=1, column=1, sticky="w", padx=8)

            ttk.Label(info_grid, text="目标坐标:").grid(row=2, column=0, sticky="w", pady=3)
            ttk.Label(info_grid, text=f"X = {t['x']},  Y = {t['y']}").grid(row=2, column=1, sticky="w", padx=8)

            ttk.Label(info_grid, text="坐标模式:").grid(row=3, column=0, sticky="w", pady=3)
            ttk.Label(info_grid, text=mode_text).grid(row=3, column=1, sticky="w", padx=8)

            btn_row = ttk.Frame(page)
            btn_row.pack(fill="x", pady=(12, 0))
            ttk.Button(
                btn_row,
                text="测试发送一行到此窗口",
                command=lambda target_obj=t: self._test_single_target(target_obj),
            ).pack(side="left")

        self.saved_win_idx %= len(self.targets)

    def _test_single_target(self, target):
        sample = self.txt_lines[0] if self.txt_lines else "测试话术"
        self._send_line_to_target(sample, target)

    def remove_target_by_index(self, idx):
        if 0 <= idx < len(self.targets):
            del self.targets[idx]
            self._rebuild_window_tabs()

    def close_current_tab(self):
        if not self.targets:
            return
        cur_tab = self.notebook.select()
        tab_ids = self.notebook.tabs()
        if cur_tab in tab_ids:
            idx = tab_ids.index(cur_tab)
            self.remove_target_by_index(idx)

    def clear_targets(self):
        self.targets.clear()
        self._rebuild_window_tabs()

    def add_target_to_list(self):
        try:
            hwnd = int(self.var_hwnd.get().strip())
            x = int(self.var_x.get().strip())
            y = int(self.var_y.get().strip())
        except ValueError:
            messagebox.showerror("参数错误", "句柄(HWND)和坐标 X, Y 必须是整数！")
            return

        title = self.var_title.get().strip() or "(无标题)"
        mode = self.var_coord_mode.get()

        self.targets.append({"hwnd": hwnd, "title": title, "x": x, "y": y, "mode": mode})
        self._rebuild_window_tabs()
        if self.notebook.tabs():
            self.notebook.select(len(self.notebook.tabs()) - 1)

    # ---------------- 话术区域与进度显示 ----------------
    def _refresh_script_box(self, active_idx=None, sent_count=0):
        total = len(self.txt_lines)
        self.listbox_lines.delete(0, tk.END)

        for i, line in enumerate(self.txt_lines, start=1):
            prefix = "▶ " if (active_idx is not None and i - 1 == active_idx) else "  "
            self.listbox_lines.insert(tk.END, f"{prefix}{i}. {line}")

        if active_idx is not None and 0 <= active_idx < total:
            self.listbox_lines.selection_clear(0, tk.END)
            self.listbox_lines.selection_set(active_idx)
            self.listbox_lines.see(active_idx)
            self.lbl_script_progress.config(
                text=f"进度：刚发第 {active_idx + 1} / {total} 条（本轮已发 {sent_count} 条）"
            )
            self.lbl_current_line_box.config(
                text=f"当前/刚发（第 {active_idx + 1} 条）：\n{self.txt_lines[active_idx]}"
            )
        else:
            self.lbl_script_progress.config(text=f"进度：就绪（共 {total} 条话术）")
            if total > 0:
                self.lbl_current_line_box.config(
                    text=f"待发第 1 条：\n{self.txt_lines[0]}"
                )
            else:
                self.lbl_current_line_box.config(text="当前/刚发：无")

        self.lbl_pause_mark.config(text=f"暂停记录: 第{self.saved_line_idx + 1}行")

    def on_listbox_select(self, event):
        if self.is_running or not self.txt_lines:
            return
        sel = self.listbox_lines.curselection()
        if sel:
            line_no = sel[0] + 1
            self.var_start_line.set(str(line_no))
            self.saved_line_idx = sel[0]
            self.lbl_pause_mark.config(text=f"暂停记录: 第{line_no}行")

    def reset_to_start(self):
        self.saved_line_idx = 0
        self.saved_win_idx = 0
        self.saved_loop_idx = 0
        self.var_start_line.set("1")
        self.var_start_mode.set("from_start")
        self._refresh_script_box(active_idx=None, sent_count=0)
        self.lbl_run_status.config(text="状态：已重置为从头开始（第 1 行）", foreground="blue")

    # ---------------- 抓取与 TXT 导入 ----------------
    def start_pick_countdown(self):
        if self.is_picking:
            return
        self.is_picking = True
        threading.Thread(target=self._pick_worker, daemon=True).start()

    def _pick_worker(self):
        for i in range(3, 0, -1):
            self.root.after(
                0,
                lambda s=i: self.lbl_status_pick.config(
                    text=f"⏳ 请将鼠标移至目标窗口输入框... {s} 秒后抓取",
                    foreground="red",
                ),
            )
            time.sleep(1)

        sx, sy = win32api.GetCursorPos()
        hwnd = win32gui.WindowFromPoint((sx, sy))
        root_hwnd = win32gui.GetAncestor(hwnd, win32con.GA_ROOT)
        if root_hwnd:
            hwnd = root_hwnd

        title = win32gui.GetWindowText(hwnd) or "(无标题窗口)"
        cx, cy = win32gui.ScreenToClient(hwnd, (sx, sy))

        def update_fields():
            self.var_hwnd.set(str(hwnd))
            self.var_title.set(title)
            if self.var_coord_mode.get() == "client":
                self.var_x.set(str(cx))
                self.var_y.set(str(cy))
            else:
                self.var_x.set(str(sx))
                self.var_y.set(str(sy))
            self.lbl_status_pick.config(
                text=f"✅ 抓取成功！屏幕({sx},{sy}) / 客户区({cx},{cy})",
                foreground="green",
            )
            self.is_picking = False

        self.root.after(0, update_fields)

    def load_txt(self):
        path = filedialog.askopenfilename(
            title="选择 TXT 文本文件",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")],
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                lines = [line.strip() for line in f if line.strip()]
        except UnicodeDecodeError:
            with open(path, "r", encoding="gbk", errors="ignore") as f:
                lines = [line.strip() for line in f if line.strip()]

        if not lines:
            messagebox.showwarning("空文件", "所选 TXT 文件没有有效文本行！")
            return

        self.txt_lines = lines
        self.saved_line_idx = 0
        self.saved_win_idx = 0
        self.saved_loop_idx = 0
        self.var_start_line.set("1")
        self.var_start_mode.set("from_start")
        self.lbl_txt_info.config(
            text=f"已加载: {path.split('/')[-1]} (共 {len(lines)} 条有效话术)"
        )
        self._refresh_script_box(active_idx=None, sent_count=0)

    # ---------------- 底层发送 ----------------
    def _get_client_xy(self, hwnd, target):
        if target["mode"] == "client":
            return int(target["x"]), int(target["y"])
        return win32gui.ScreenToClient(hwnd, (int(target["x"]), int(target["y"])))

    def _find_child_at_client_xy(self, root_hwnd, cx, cy):
        cur_hwnd = root_hwnd
        cur_x, cur_y = cx, cy
        while True:
            child = win32gui.ChildWindowFromPointEx(
                cur_hwnd,
                (cur_x, cur_y),
                win32con.CWP_SKIPINVISIBLE | win32con.CWP_SKIPTRANSPARENT,
            )
            if not child or child == cur_hwnd:
                break
            sx, sy = win32gui.ClientToScreen(cur_hwnd, (cur_x, cur_y))
            next_x, next_y = win32gui.ScreenToClient(child, (sx, sy))
            cur_hwnd = child
            cur_x, cur_y = next_x, next_y
        return cur_hwnd, cur_x, cur_y

    def _send_background_no_mouse(self, line, target):
        hwnd = target["hwnd"]
        if not win32gui.IsWindow(hwnd):
            return False

        cx, cy = self._get_client_xy(hwnd, target)
        target_hwnd, tx, ty = self._find_child_at_client_xy(hwnd, cx, cy)
        lparam_pos = win32api.MAKELONG(max(0, tx), max(0, ty))

        win32gui.PostMessage(
            target_hwnd, win32con.WM_LBUTTONDOWN, win32con.MK_LBUTTON, lparam_pos
        )
        time.sleep(0.05)
        win32gui.PostMessage(target_hwnd, win32con.WM_LBUTTONUP, 0, lparam_pos)
        time.sleep(0.08)

        for ch in line:
            win32gui.PostMessage(target_hwnd, win32con.WM_CHAR, ord(ch), 0)
            time.sleep(0.01)

        if self.var_press_enter.get():
            time.sleep(0.05)
            win32gui.PostMessage(target_hwnd, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
            time.sleep(0.03)
            win32gui.PostMessage(target_hwnd, win32con.WM_KEYUP, win32con.VK_RETURN, 0)

        return True

    def _send_foreground_click_paste(self, line, target):
        hwnd = target["hwnd"]
        if not win32gui.IsWindow(hwnd):
            return False

        if win32gui.IsIconic(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)

        try:
            win32gui.SetForegroundWindow(hwnd)
        except Exception:
            pyautogui.press("alt")
            win32gui.SetForegroundWindow(hwnd)

        time.sleep(0.15)

        if target["mode"] == "client":
            sx, sy = win32gui.ClientToScreen(hwnd, (target["x"], target["y"]))
        else:
            sx, sy = target["x"], target["y"]

        pyautogui.click(sx, sy)
        time.sleep(0.1)

        pyperclip.copy(line)
        pyautogui.hotkey("ctrl", "v")
        time.sleep(0.1)

        if self.var_press_enter.get():
            pyautogui.press("enter")
        return True

    def _send_line_to_target(self, line, target):
        if self.var_exec_mode.get() == "background":
            return self._send_background_no_mouse(line, target)
        return self._send_foreground_click_paste(line, target)

    # ---------------- 发送调度 ----------------
    def start_sending(self):
        if not self.targets:
            messagebox.showwarning("缺少窗口", "请先抓取并添加至少一个窗口页面！")
            return
        if not self.txt_lines:
            messagebox.showwarning("缺少话术", "请先导入 TXT 文件！")
            return

        try:
            min_sec = float(self.var_interval_min.get())
            max_sec = float(self.var_interval_max.get())
            loops = int(self.var_loops.get())
            custom_line_num = int(self.var_start_line.get())
        except ValueError:
            messagebox.showerror("参数错误", "间隔时间、循环轮数和行号必须是数字！")
            return

        if loops < 1:
            messagebox.showerror("参数错误", "循环轮数至少为 1！")
            return

        total_lines = len(self.txt_lines)
        start_mode = self.var_start_mode.get()

        if start_mode == "from_paused":
            start_line_idx = min(self.saved_line_idx, total_lines - 1)
            start_win_idx = self.saved_win_idx % len(self.targets)
            start_loop_idx = min(self.saved_loop_idx, loops - 1)
        else:
            if custom_line_num != 1:
                if custom_line_num < 1 or custom_line_num > total_lines:
                    messagebox.showerror(
                        "行号超出范围",
                        f"当前 TXT 共 {total_lines} 条，请输入 1 到 {total_lines} 之间的行号！",
                    )
                    return
                start_line_idx = custom_line_num - 1
            else:
                start_line_idx = 0
            start_win_idx = 0
            start_loop_idx = 0

        self.is_running = True
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        threading.Thread(
            target=self._send_worker,
            args=(
                min_sec,
                max_sec,
                loops,
                start_loop_idx,
                start_line_idx,
                start_win_idx,
                start_mode == "from_start",
            ),
            daemon=True,
        ).start()

    def stop_sending(self):
        self.is_running = False
        self.lbl_run_status.config(text="状态：正在暂停并保存位置...", foreground="orange")

    def _send_worker(
        self,
        min_sec,
        max_sec,
        loops,
        start_loop_idx,
        start_line_idx,
        start_win_idx,
        allow_shuffle,
    ):
        total_sent = 0
        paused = False
        send_mode = self.var_send_mode.get()

        base_lines = list(self.txt_lines)
        if self.var_random_line.get() and allow_shuffle and start_line_idx == 0:
            random.shuffle(base_lines)

        for loop_idx in range(start_loop_idx, loops):
            if not self.is_running:
                paused = True
                break

            first_line = start_line_idx if loop_idx == start_loop_idx else 0

            if send_mode == "rotate_line":
                # 轮流发不同句：第1句→窗1，第2句→窗2...
                for line_idx in range(first_line, len(base_lines)):
                    if not self.is_running:
                        paused = True
                        self.saved_line_idx = line_idx
                        self.saved_loop_idx = loop_idx
                        break

                    active_targets = list(self.targets)
                    if not active_targets:
                        paused = True
                        self.saved_line_idx = line_idx
                        self.saved_loop_idx = loop_idx
                        break

                    win_idx = line_idx % len(active_targets)
                    target = active_targets[win_idx]
                    line = base_lines[line_idx]

                    sent_ok = self._send_line_to_target(line, target)
                    if not sent_ok:
                        continue

                    total_sent += 1
                    next_idx = line_idx + 1 if line_idx + 1 < len(base_lines) else 0
                    self.saved_line_idx = next_idx
                    self.saved_win_idx = next_idx % len(active_targets)
                    self.saved_loop_idx = loop_idx

                    win_num = win_idx + 1
                    self.root.after(
                        0,
                        lambda c=total_sent, l_idx=line_idx, wn=win_num, t=target["title"]: (
                            self._refresh_script_box(active_idx=l_idx, sent_count=c),
                            self.lbl_run_status.config(
                                text=f"状态：运行中 (已发 {c} 条 | 刚发第{l_idx + 1}条 -> #{wn} {t[:10]})",
                                foreground="green",
                            ),
                        ),
                    )

                    delay = random.uniform(min_sec, max(min_sec, max_sec))
                    time.sleep(delay)

                if paused:
                    break
            else:
                # 同句发遍所有窗：同一句话依次发给列表里每个窗口，再换下一句
                first_win = start_win_idx if loop_idx == start_loop_idx else 0
                for line_idx in range(first_line, len(base_lines)):
                    if not self.is_running:
                        paused = True
                        self.saved_line_idx = line_idx
                        self.saved_win_idx = first_win
                        self.saved_loop_idx = loop_idx
                        break

                    active_targets = list(self.targets)
                    if not active_targets:
                        paused = True
                        self.saved_line_idx = line_idx
                        self.saved_win_idx = first_win
                        self.saved_loop_idx = loop_idx
                        break

                    line = base_lines[line_idx]
                    w_start = (first_win if line_idx == first_line else 0) % len(active_targets)

                    for w_idx in range(w_start, len(active_targets)):
                        if not self.is_running:
                            paused = True
                            self.saved_line_idx = line_idx
                            self.saved_win_idx = w_idx
                            self.saved_loop_idx = loop_idx
                            break

                        target = active_targets[w_idx]
                        sent_ok = self._send_line_to_target(line, target)
                        if not sent_ok:
                            continue

                        total_sent += 1
                        if w_idx + 1 < len(active_targets):
                            self.saved_line_idx = line_idx
                            self.saved_win_idx = w_idx + 1
                        else:
                            self.saved_line_idx = line_idx + 1 if line_idx + 1 < len(base_lines) else 0
                            self.saved_win_idx = 0
                        self.saved_loop_idx = loop_idx

                        self.root.after(
                            0,
                            lambda c=total_sent, l_idx=line_idx, wn=w_idx + 1, t=target["title"]: (
                                self._refresh_script_box(active_idx=l_idx, sent_count=c),
                                self.lbl_run_status.config(
                                    text=f"状态：运行中 (已发 {c} 条 | 第{l_idx + 1}条 -> #{wn} {t[:10]})",
                                    foreground="green",
                                ),
                            ),
                        )

                        delay = random.uniform(min_sec, max(min_sec, max_sec))
                        time.sleep(delay)

                    if paused:
                        break

                if paused:
                    break

        self.is_running = False
        self.root.after(0, self._on_finished, total_sent, paused)

    def _on_finished(self, total_sent, paused):
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")
        self.lbl_pause_mark.config(text=f"暂停记录: 第{self.saved_line_idx + 1}行")

        if paused:
            self.var_start_mode.set("from_paused")
            self.lbl_run_status.config(
                text=f"状态：已暂停（已发 {total_sent} 条，下次可从第 {self.saved_line_idx + 1} 条继续）",
                foreground="orange",
            )
        else:
            self.saved_line_idx = 0
            self.saved_win_idx = 0
            self.saved_loop_idx = 0
            self.lbl_pause_mark.config(text="暂停记录: 第1行")
            self.lbl_run_status.config(
                text=f"状态：已完成（本次共发 {total_sent} 条）",
                foreground="blue",
            )
            messagebox.showinfo("完成", f"发送任务结束，本次共发送 {total_sent} 条话术！")


if __name__ == "__main__":
    pyautogui.FAILSAFE = True
    root = tk.Tk()
    app = MultiWindowSenderApp(root)
    root.mainloop()
