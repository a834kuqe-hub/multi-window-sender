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
        self.root.title("多窗口句柄坐标抓取 & TXT 群发助手")
        self.root.geometry("820x620")
        self.root.resizable(True, True)

        self.is_running = False
        self.is_picking = False
        self.txt_lines = []
        self.targets = []  # 存储字典: {hwnd, title, x, y, mode}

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
            self.root, text="2. 待发送多窗口列表", padding=10
        )
        frame_list.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("hwnd", "title", "coord", "mode")
        self.tree = ttk.Treeview(
            frame_list, columns=columns, show="headings", height=7
        )
        self.tree.heading("hwnd", text="窗口句柄 (HWND)")
        self.tree.heading("title", text="窗口标题")
        self.tree.heading("coord", text="点击坐标 (X, Y)")
        self.tree.heading("mode", text="坐标模式")

        self.tree.column("hwnd", width=120, anchor="center")
        self.tree.column("title", width=340, anchor="w")
        self.tree.column("coord", width=130, anchor="center")
        self.tree.column("mode", width=110, anchor="center")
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
            text="测试点击选中窗口坐标",
            command=self.test_click_selected,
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

        ttk.Label(frame_txt, text="发送间隔(秒):").grid(
            row=1, column=0, sticky="e", pady=8
        )
        self.var_interval_min = tk.StringVar(value="1.0")
        ttk.Entry(frame_txt, textvariable=self.var_interval_min, width=6).grid(
            row=1, column=1, sticky="w", padx=2
        )
        ttk.Label(frame_txt, text="至").grid(row=1, column=2)
        self.var_interval_max = tk.StringVar(value="2.5")
        ttk.Entry(frame_txt, textvariable=self.var_interval_max, width=6).grid(
            row=1, column=3, sticky="w", padx=2
        )

        ttk.Label(frame_txt, text="循环轮数:").grid(
            row=1, column=4, sticky="e", padx=(15, 2)
        )
        self.var_loops = tk.StringVar(value="1")
        ttk.Entry(frame_txt, textvariable=self.var_loops, width=6).grid(
            row=1, column=5, sticky="w"
        )

        self.var_press_enter = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            frame_txt,
            text="发送后自动按 Enter 回车",
            variable=self.var_press_enter,
        ).grid(row=2, column=0, columnspan=2, sticky="w")

        self.var_random_line = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            frame_txt,
            text="随机抽取 TXT 行发送",
            variable=self.var_random_line,
        ).grid(row=2, column=2, columnspan=2, sticky="w")

        # ================= 4. 底部：运行控制与日志 =================
        frame_ctrl = ttk.Frame(self.root, padding=10)
        frame_ctrl.pack(fill="x", padx=10)

        self.btn_start = ttk.Button(
            frame_ctrl, text="▶ 开始多窗口发送", command=self.start_sending
        )
        self.btn_start.pack(side="left", ipadx=15, ipady=5)

        self.btn_stop = ttk.Button(
            frame_ctrl,
            text="⏹ 停止发送",
            command=self.stop_sending,
            state="disabled",
        )
        self.btn_stop.pack(side="left", padx=10, ipadx=10, ipady=5)

        self.lbl_run_status = ttk.Label(
            frame_ctrl, text="状态：就绪", foreground="blue"
        )
        self.lbl_run_status.pack(side="right")

    # ---------------- 核心功能逻辑 ----------------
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
        mode_text = "客户区坐标" if mode == "client" else "屏幕坐标"

        self.targets.append(
            {"hwnd": hwnd, "title": title, "x": x, "y": y, "mode": mode}
        )
        self.tree.insert(
            "", "end", values=(hwnd, title, f"({x}, {y})", mode_text)
        )

    def remove_selected(self):
        selected = self.tree.selection()
        for item in selected:
            idx = self.tree.index(item)
            self.tree.delete(item)
            del self.targets[idx]

    def clear_targets(self):
        self.tree.delete(*self.tree.get_children())
        self.targets.clear()

    def test_click_selected(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showinfo("提示", "请先在列表中选中一个窗口！")
            return
        idx = self.tree.index(selected[0])
        self._activate_and_click(self.targets[idx])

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
        self.lbl_txt_info.config(
            text=f"已加载: {path.split('/')[-1]} (共 {len(lines)} 条有效内容)"
        )

    def _activate_and_click(self, target):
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
        return True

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
        except ValueError:
            messagebox.showerror("设置错误", "间隔时间和循环轮数必须是数字！")
            return

        self.is_running = True
        self.btn_start.config(state="disabled")
        self.btn_stop.config(state="normal")
        threading.Thread(
            target=self._send_worker, args=(min_sec, max_sec, loops), daemon=True
        ).start()

    def stop_sending(self):
        self.is_running = False
        self.lbl_run_status.config(text="状态：正在停止...", foreground="orange")

    def _send_worker(self, min_sec, max_sec, loops):
        total_sent = 0
        for loop_idx in range(loops):
            if not self.is_running:
                break

            lines_to_send = list(self.txt_lines)
            if self.var_random_line.get():
                random.shuffle(lines_to_send)

            for line in lines_to_send:
                if not self.is_running:
                    break

                for target in self.targets:
                    if not self.is_running:
                        break

                    ok = self._activate_and_click(target)
                    if not ok:
                        continue

                    pyperclip.copy(line)
                    pyautogui.hotkey("ctrl", "v")
                    time.sleep(0.1)

                    if self.var_press_enter.get():
                        pyautogui.press("enter")

                    total_sent += 1
                    self.root.after(
                        0,
                        lambda c=total_sent, t=target["title"]: (
                            self.lbl_run_status.config(
                                text=f"状态：运行中 (已发 {c} 条 -> {t[:10]})",
                                foreground="green",
                            )
                        ),
                    )

                    delay = random.uniform(min_sec, max(min_sec, max_sec))
                    time.sleep(delay)

        self.is_running = False
        self.root.after(0, self._on_finished, total_sent)

    def _on_finished(self, total_sent):
        self.btn_start.config(state="normal")
        self.btn_stop.config(state="disabled")
        self.lbl_run_status.config(
            text=f"状态：已完成 (共发送 {total_sent} 条)", foreground="blue"
        )
        messagebox.showinfo("完成", f"发送任务结束，共发送 {total_sent} 条消息！")


if __name__ == "__main__":
    pyautogui.FAILSAFE = True
    root = tk.Tk()
    app = MultiWindowSenderApp(root)
    root.mainloop()
