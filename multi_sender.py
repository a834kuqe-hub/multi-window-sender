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
        ctypes.windll.user32.SetProcessDpiAware()
    except Exception:
        pass


class MultiWindowSenderApp:

    def __init__(self, root):
        self.root = root
        self.root.title("多窗口句柄坐标抓取 & TXT 轮流群发助手 (支持断点续发/指定起始行)")
        self.root.geometry("880x700")
        self.root.resizable(True, True)

        self.is_running = False
        self.is_picking = False
        self.txt_lines = []
        self.targets = []  # 存储字典: {hwnd, title, x, y, mode}

        # 进度记忆状态（1-based 行号与 0-based 窗口索引）
        self.saved_line_idx = 0       # 0 表示从第 1 行开始
        self.saved_win_idx = 0        # 0 表示从第 1 个窗口开始
        self.saved_loop_idx = 0       # 0 表示第 1 轮

        self._build_ui()

    def _build_ui(self):
        # ================= 1. 顶部：窗口与坐标抓取区 =================
        frame_grab = ttk.LabelFrame(
            self.root, text="1. 窗口句柄 & 坐标抓取", padding=10
        )
        frame_grab.pack(fill="x", padx=10, pady=5)

        btn_pick = ttk.Button(
            frame_grab,
            text="🎯 拾取窗口与坐标 (点击后3秒内移到目标输入框)",
            command=self.start_pick_countdown,
        )
        btn_pick.grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))

        self.lbl_status_pick = ttk.Label(
            frame_grab,
            text="提示：将鼠标停留在目标窗口的输入框位置",
            foreground="gray",
        )
        self.lbl_status_pick.grid(
            row=0, column=4, columnspan=4, sticky="w", padx=10
        )

        ttk.Label(frame_grab, text="句柄(HWND):").grid(
            row=1, column=0, sticky="e"
        )
        self.var_hwnd = tk.StringVar()
        ttk.Entry(frame_grab, textvariable=self.var_hwnd, width=12).grid(
            row=1, column=1, padx=4
        )

        ttk.Label(frame_grab, text="窗口标题:").grid(
            row=1, column=2, sticky="e"
        )
        self.var_title = tk.StringVar()
        ttk.Entry(frame_grab, textvariable=self.var_title, width=22).grid(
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
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=5)
        ttk.Radiobutton(
            frame_grab,
            text="屏幕绝对坐标",
            variable=self.var_coord_mode,
            value="screen",
        ).grid(row=2, column=2, columnspan=2, sticky="w", pady=5)

        ttk.Button(
            frame_grab,
            text="➕ 添加到发送列表",
            command=self.add_target_to_list,
        ).grid(row=2, column=4, columnspan=4, sticky="e", pady=5)

        # ================= 2. 中部：多窗口目标列表 =================
        frame_list = ttk.LabelFrame(
            self.root, text="2. 待发送多窗口列表 (按顺序轮流接收下一句)", padding=10
        )
        frame_list.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("order", "hwnd", "title", "coord", "mode")
        self.tree = ttk.Treeview(
            frame_list, columns=columns, show="headings", height=5
        )
        self.tree.heading("order", text="轮次序号")
        self.tree.heading("hwnd", text="窗口句柄 (HWND)")
        self.tree.heading("title", text="窗口标题")
        self.tree.heading("coord", text="点击坐标 (X, Y)")
        self.tree.heading("mode", text="坐标模式")

        self.tree.column("order", width=70, anchor="center")
        self.tree.column("hwnd", width=110, anchor="center")
        self.tree.column("title", width=330, anchor="w")
        self.tree.column("coord", width=120, anchor="center")
        self.tree.column("mode", width=100, anchor="center")
        self.tree.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(
            frame_list, orient="vertical", command=self.tree.yview
        )
        self.tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side="right", fill="y")

        btn_list_ops = ttk.Frame(self.root)
        btn_list_ops.pack(fill="x", padx=10)
        ttk.Button(
            btn_list_ops, text="删除选中窗口", command=self.remove_selected
        ).pack(side="left", padx=2)
        ttk.Button(
            btn_list_ops, text="清空全部", command=self.clear_targets
        ).pack(side="left", padx=5)
        ttk.Button(
            btn_list_ops,
            text="测试发送一行到选中窗口",
            command=self.test_send_selected,
        ).pack(side="right", padx=2)

        # ================= 3. 下部：TXT 导入与发送设置 =================
        frame_txt = ttk.LabelFrame(
            self.root, text="3. 导入 TXT 与发送配置", padding=10
        )
        frame_txt.pack(fill="x", padx=10, pady=5)

        ttk.Button(
            frame_txt, text="📂 导入 TXT 文件", command=self.load_txt
        ).grid(row=0, column=0, sticky="w")
        self.lbl_txt_info = ttk.Label(
            frame_txt, text="未加载文件 (按行分割，每行一条内容)"
        )
        self.lbl_txt_info.grid(
            row=0, column=1, columnspan=5, sticky="w", padx=10
        )

        # 起始位置选择：从指定行开始 或 从上次暂停/停止位置继续
        ttk.Label(frame_txt, text="起始位置:").grid(
            row=1, column=0, sticky="e", pady=6
        )
        self.var_start_mode = tk.StringVar(value="from_line")
        ttk.Radiobutton(
            frame_txt,
            text="从第几行开始:",
            variable=self.var_start_mode,
            value="from_line",
        ).grid(row=1, column=1, sticky="w")

        self.var_start_line = tk.StringVar(value="1")
        ttk.Entry(frame_txt, textvariable=self.var_start_line, width=6).grid(
            row=1, column=2, sticky="w", padx=(0, 8)
        )

        ttk.Radiobutton(
            frame_txt,
            text="从上次暂停处继续",
            variable=self.var_start_mode,
            value="resume",
        ).grid(row=1, column=3, columnspan=2, sticky="w")

        self.lbl_checkpoint = ttk.Label(
            frame_txt, text="上次记录: 第1行", foreground="#555555"
        )
        self.lbl_checkpoint.grid(row=1, column=5, sticky="w", padx=6)

        ttk.Label(frame_txt, text="发送间隔(秒):").grid(
            row=2, column=0, sticky="e", pady=6
        )
        self.var_interval_min = tk.StringVar(value="1.0")
        ttk.Entry(frame_txt, textvariable=self.var_interval_min, width=6).grid(
            row=2, column=1, sticky="w", padx=2
        )
        ttk.Label(frame_txt, text="至").grid(row=2, column=2, sticky="w")
        self.var_interval_max = tk.StringVar(value="2.5")
        ttk.Entry(frame_txt, textvariable=self.var_interval_max, width=6).grid(
            row=2, column=3, sticky="w", padx=2
        )

        ttk.Label(frame_txt, text="循环轮数:").grid(
            row=2, column=4, sticky="e", padx=(10, 2)
        )
        self.var_loops = tk.StringVar(value="1")
        ttk.Entry(frame_txt, textvariable=self.var_loops, width=6).grid(
            row=2, column=5, sticky="w"
        )

        ttk.Label(frame_txt, text="句序分配:").grid(
            row=3, column=0, sticky="e", pady=4
        )
        self.var_send_mode = tk.StringVar(value="rotate_line")
        ttk.Radiobutton(
            frame_txt,
            text="轮流发不同句 (1句→窗1, 2句→窗2)",
            variable=self.var_send_mode,
            value="rotate_line",
        ).grid(row=3, column=1, columnspan=3, sticky="w")
        ttk.Radiobutton(
            frame_txt,
            text="同句发遍所有窗 (1句→窗1, 1句→窗2)",
            variable=self.var_send_mode,
            value="same_line_all_win",
        ).grid(row=3, column=4, columnspan=2, sticky="w")

        ttk.Label(frame_txt, text="发送方式:").grid(
            row=4, column=0, sticky="e", pady=4
        )
        self.var_exec_mode = tk.StringVar(value="background")
        ttk.Radiobutton(
            frame_txt,
            text="后台静默发 (不抢鼠标/不切窗口，推荐)",
            variable=self.var_exec_mode,
            value="background",
        ).grid(row=4, column=1, columnspan=3, sticky="w")
        ttk.Radiobutton(
            frame_txt,
            text="前台点击+粘贴 (兼容网页/特殊窗口)",
            variable=self.var_exec_mode,
            value="foreground",
        ).grid(row=4, column=4, columnspan=2, sticky="w")

        self.var_press_enter = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            frame_txt,
            text="发送后自动按 Enter 回车",
            variable=self.var_press_enter,
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(4, 0))

        self.var_random_line = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frame_txt,
            text="打乱 TXT 句序 (仅从第1行开始时生效)",
            variable=self.var_random_line,
        ).grid(row=5, column=2, columnspan=3, sticky="w", pady=(4, 0))

        # ================= 4. 底部：运行控制与日志 =================
        frame_ctrl = ttk.Frame(self.root, padding=10)
        frame_ctrl.pack(fill="x", padx=10)

        self.btn_start = ttk.Button(
            frame_ctrl, text="▶ 开始发送", command=self.start_sending
        )
        self.btn_start.pack(side="left", ipadx=15, ipady=5)

        self.btn_stop = ttk.Button(
            frame_ctrl,
            text="⏸ 暂停发送",
            command=self.stop_sending,
            state="disabled",
        )
        self.btn_stop.pack(side="left", padx=10, ipadx=10, ipady=5)

        ttk.Button(
            frame_ctrl,
            text="重置进度为第1行",
            command=self.reset_checkpoint,
        ).pack(side="left", padx=5, ipady=5)

        self.lbl_run_status = ttk.Label(
            frame_ctrl, text="状态：就绪", foreground="blue"
        )
        self.lbl_run_status.pack(side="right")

    # ---------------- 核心功能逻辑 ----------------
    def _update_checkpoint_ui(self):
        line_human = self.saved_line_idx + 1
        win_human = self.saved_win_idx + 1 if self.targets else 1
        self.lbl_checkpoint.config(
            text=f"上次记录: 第{line_human}行 / 第{win_human}窗"
        )

    def reset_checkpoint(self):
        self.saved_line_idx = 0
        self.saved_win_idx = 0
        self.saved_loop_idx = 0
        self.var_start_line.set("1")
        self._update_checkpoint_ui()
        self.lbl_run_status.config(text="状态：已重置为第 1 行", foreground="blue")

    def _refresh_tree_order(self):
        self.tree.delete(*self.tree.get_children())
        for idx, t in enumerate(self.targets, start=1):
            mode_text = "客户区坐标" if t["mode"] == "client" else "屏幕坐标"
            self.tree.insert(
                "",
                "end",
                values=(idx, t["hwnd"], t["title"], f"({t['x']}, {t['y']})", mode_text),
            )
        self._update_checkpoint_ui()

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

        self.targets.append(
            {"hwnd": hwnd, "title": title, "x": x, "y": y, "mode": mode}
        )
        self._refresh_tree_order()

    def remove_selected(self):
        selected = self.tree.selection()
        for item in reversed(selected):
            idx = self.tree.index(item)
            del self.targets[idx]
        if self.targets:
            self.saved_win_idx %= len(self.targets)
        else:
            self.saved_win_idx = 0
        self._refresh_tree_order()

    def clear_targets(self):
        self.targets.clear()
        self.saved_win_idx = 0
        self._refresh_tree_order()

    def test_send_selected(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("提示", "请先在列表中选中一个窗口！")
            return
        idx = self.tree.index(selected[0])
        sample = self.txt_lines[0] if self.txt_lines else "测试消息"
        self._send_line_to_target(sample, self.targets[idx])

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
        self._update_checkpoint_ui()
        self.lbl_txt_info.config(
            text=f"已加载: {path.split('/')[-1]} (共 {len(lines)} 条有效内容)"
        )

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

    def start_sending(self):
        if not self.targets:
            messagebox.showwarning("缺少目标", "请先抓取并添加至少一个窗口！")
            return
        if not self.txt_lines:
            messagebox.showwarning("缺少内容", "请先导入 TXT 文件！")
            return

        try:
            min_sec = float(self.var_interval_min.get())
            max_sec = float(self.var_interval_max.get())
            loops = int(self.var_loops.get())
            start_line_num = int(self.var_start_line.get())
        except ValueError:
            messagebox.showerror("设置错误", "间隔时间、循环轮数和起始行号必须是数字！")
            return

        if loops < 1:
            messagebox.showerror("设置错误", "循环轮数至少为 1！")
            return

        total_lines = len(self.txt_lines)
        if self.var_start_mode.get() == "from_line":
            if start_line_num < 1 or start_line_num > total_lines:
                messagebox.showerror(
                    "起始行号超出范围",
                    f"当前 TXT 共 {total_lines} 行，请输入 1 到 {total_lines} 之间的行号！",
                )
                return
            start_line_idx = start_line_num - 1
            start_win_idx = start_line_idx % len(self.targets)
            start_loop_idx = 0
        else:
            # 从上次暂停/停止位置继续
            start_line_idx = min(self.saved_line_idx, total_lines - 1)
            start_win_idx = self.saved_win_idx % len(self.targets)
            start_loop_idx = min(self.saved_loop_idx, loops - 1)

        self.is_running = True
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        threading.Thread(
            target=self._send_worker,
            args=(min_sec, max_sec, loops, start_loop_idx, start_line_idx, start_win_idx),
            daemon=True,
        ).start()

    def stop_sending(self):
        self.is_running = False
        self.lbl_run_status.config(text="状态：正在暂停并保存进度...", foreground="orange")

    def _record_progress(self, loop_idx, line_idx, win_idx):
        self.saved_loop_idx = loop_idx
        self.saved_line_idx = line_idx
        self.saved_win_idx = win_idx
        self.root.after(0, self._update_checkpoint_ui)

    def _send_worker(self, min_sec, max_sec, loops, start_loop_idx, start_line_idx, start_win_idx):
        total_sent = 0
        win_count = len(self.targets)
        mode = self.var_send_mode.get()
        paused = False

        base_lines = list(self.txt_lines)
        if self.var_random_line.get() and self.var_start_mode.get() == "from_line":
            random.shuffle(base_lines)

        for loop_idx in range(start_loop_idx, loops):
            if not self.is_running:
                paused = True
                break

            first_line = start_line_idx if loop_idx == start_loop_idx else 0

            if mode == "rotate_line":
                for line_idx in range(first_line, len(base_lines)):
                    if not self.is_running:
                        paused = True
                        self._record_progress(loop_idx, line_idx, line_idx % win_count)
                        break

                    win_idx = line_idx % win_count
                    target = self.targets[win_idx]
                    line = base_lines[line_idx]

                    sent_ok = self._send_line_to_target(line, target)
                    if not sent_ok:
                        continue

                    total_sent += 1
                    # 成功后把下次起点指向下一条
                    next_line_idx = line_idx + 1
                    if next_line_idx >= len(base_lines):
                        next_line_idx = 0
                    self._record_progress(loop_idx, next_line_idx, next_line_idx % win_count)

                    win_num = win_idx + 1
                    self.root.after(
                        0,
                        lambda c=total_sent, lnum=line_idx + 1, wn=win_num, t=target["title"]: (
                            self.lbl_run_status.config(
                                text=f"状态：运行中 (已发 {c} 条 | 刚发第{lnum}行 -> 第{wn}窗: {t[:10]})",
                                foreground="green",
                            )
                        ),
                    )

                    delay = random.uniform(min_sec, max(min_sec, max_sec))
                    time.sleep(delay)

                if paused:
                    break
            else:
                first_win = start_win_idx if loop_idx == start_loop_idx else 0
                for line_idx in range(first_line, len(base_lines)):
                    if not self.is_running:
                        paused = True
                        self._record_progress(loop_idx, line_idx, first_win)
                        break

                    line = base_lines[line_idx]
                    w_start = first_win if line_idx == first_line else 0

                    for w_idx in range(w_start, win_count):
                        if not self.is_running:
                            paused = True
                            self._record_progress(loop_idx, line_idx, w_idx)
                            break

                        target = self.targets[w_idx]
                        sent_ok = self._send_line_to_target(line, target)
                        if not sent_ok:
                            continue

                        total_sent += 1
                        next_w = w_idx + 1
                        next_l = line_idx
                        if next_w >= win_count:
                            next_w = 0
                            next_l = line_idx + 1 if line_idx + 1 < len(base_lines) else 0
                        self._record_progress(loop_idx, next_l, next_w)

                        self.root.after(
                            0,
                            lambda c=total_sent, lnum=line_idx + 1, wn=w_idx + 1, t=target["title"]: (
                                self.lbl_run_status.config(
                                    text=f"状态：运行中 (已发 {c} 条 | 第{lnum}行 -> 第{wn}窗: {t[:10]})",
                                    foreground="green",
                                )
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
        self._update_checkpoint_ui()

        if paused:
            next_line = self.saved_line_idx + 1
            self.lbl_run_status.config(
                text=f"状态：已暂停 (已发 {total_sent} 条，下次可从第 {next_line} 行继续)",
                foreground="orange",
            )
            self.var_start_mode.set("resume")
        else:
            self.lbl_run_status.config(
                text=f"状态：已完成 (本次共发送 {total_sent} 条)",
                foreground="blue",
            )
            messagebox.showinfo("完成", f"发送任务结束，本次共发送 {total_sent} 条消息！")


if __name__ == "__main__":
    pyautogui.FAILSAFE = True
    root = tk.Tk()
    app = MultiWindowSenderApp(root)
    root.mainloop()
