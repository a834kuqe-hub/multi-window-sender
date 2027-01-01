import io
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

import win32clipboard
import win32con
import win32gui
from PIL import Image, ImageTk
import pyperclip
import pyautogui

# 降低 pyautogui 默认延迟，操作更跟手
pyautogui.PAUSE = 0.05


def copy_image_to_clipboard(image_path: str) -> None:
    """将图片转换为 BMP 格式并写入 Windows 剪贴板"""
    image = Image.open(image_path).convert("RGB")
    output = io.BytesIO()
    image.save(output, "BMP")
    data = output.getvalue()[14:]  # 去掉 BMP 文件头，保留 DIB 数据
    output.close()

    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32con.CF_DIB, data)
    finally:
        win32clipboard.CloseClipboard()


class QuickImageTextSender:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("图文快捷发送工具")
        self.root.geometry("460x560")
        self.root.attributes("-topmost", True)  # 默认置顶，方便边聊边点

        self.image_path = None
        self.preview_photo = None
        self.target_hwnd = None

        self._build_ui()

    def _build_ui(self):
        # 1. 顶部：图片上传与预览
        img_frame = tk.LabelFrame(self.root, text="1. 图片选择", padx=8, pady=6)
        img_frame.pack(fill="x", padx=10, pady=(10, 6))

        btn_row = tk.Frame(img_frame)
        btn_row.pack(fill="x")
        tk.Button(btn_row, text="上传/更换图片", command=self.select_image).pack(side="left")
        tk.Button(btn_row, text="清除图片", command=self.clear_image).pack(side="left", padx=6)
        self.img_label_name = tk.Label(btn_row, text="未选择图片", fg="#666")
        self.img_label_name.pack(side="left", padx=6)

        self.preview_label = tk.Label(img_frame, text="图片预览区", bg="#f2f2f2", width=40, height=7)
        self.preview_label.pack(pady=(6, 0))

        # 2. 中部：话术输入
        text_frame = tk.LabelFrame(self.root, text="2. 话术内容（支持多语言和 Emoji）", padx=8, pady=6)
        text_frame.pack(fill="both", expand=True, padx=10, pady=6)

        self.text_box = scrolledtext.ScrolledText(text_frame, wrap=tk.WORD, height=6, font=("Microsoft YaHei", 10))
        self.text_box.pack(fill="both", expand=True)

        # 3. 发送设置
        opt_frame = tk.LabelFrame(self.root, text="3. 发送设置", padx=8, pady=6)
        opt_frame.pack(fill="x", padx=10, pady=6)

        self.auto_enter = tk.BooleanVar(value=True)
        tk.Checkbutton(opt_frame, text="粘贴后自动按 Enter 发送", variable=self.auto_enter).grid(row=0, column=0, sticky="w")

        self.topmost_var = tk.BooleanVar(value=True)
        tk.Checkbutton(opt_frame, text="窗口置顶", variable=self.topmost_var, command=self.toggle_topmost).grid(
            row=0, column=1, sticky="w", padx=12
        )

        tk.Label(opt_frame, text="切换等待(秒):").grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.delay_var = tk.DoubleVar(value=1.5)
        tk.Spinbox(opt_frame, from_=0.2, to=5.0, increment=0.1, textvariable=self.delay_var, width=6).grid(
            row=1, column=1, sticky="w", padx=12, pady=(4, 0)
        )

        # 目标窗口绑定（可选）
        bind_row = tk.Frame(opt_frame)
        bind_row.grid(row=2, column=0, columnspan=2, sticky="we", pady=(6, 0))
        tk.Button(bind_row, text="绑定当前窗口(3秒后抓取)", command=self.bind_window_countdown).pack(side="left")
        tk.Button(bind_row, text="解除绑定", command=self.unbind_window).pack(side="left", padx=6)
        self.bind_status = tk.Label(bind_row, text="未绑定（将倒计时后发给当前鼠标焦点窗口）", fg="#666")
        self.bind_status.pack(side="left", padx=4)

        # 4. 底部：一键发送按钮
        send_frame = tk.Frame(self.root, padx=10, pady=10)
        send_frame.pack(fill="x")

        self.send_btn = tk.Button(
            send_frame,
            text="点此发送（图片 + 话术）",
            bg="#1a73e8",
            fg="white",
            font=("Microsoft YaHei", 12, "bold"),
            height=2,
            command=self.start_send,
        )
        self.send_btn.pack(fill="x")

        self.status_label = tk.Label(self.root, text="就绪", fg="#333", anchor="w")
        self.status_label.pack(fill="x", padx=12, pady=(0, 8))

    def toggle_topmost(self):
        self.root.attributes("-topmost", self.topmost_var.get())

    def select_image(self):
        path = filedialog.askopenfilename(
            title="选择图片",
            filetypes=[("图片文件", "*.png;*.jpg;*.jpeg;*.bmp;*.webp"), ("所有文件", "*.*")],
        )
        if not path:
            return
        try:
            img = Image.open(path)
            img.thumbnail((320, 120))
            self.preview_photo = ImageTk.PhotoImage(img)
            self.preview_label.config(image=self.preview_photo, text="", width=0, height=0)
            self.image_path = path
            name = path.split("/")[-1].split("\\")[-1]
            self.img_label_name.config(text=name, fg="#1a73e8")
            self.status_label.config(text=f"已加载图片：{name}")
        except Exception as e:
            messagebox.showerror("图片加载失败", str(e))

    def clear_image(self):
        self.image_path = None
        self.preview_photo = None
        self.preview_label.config(image="", text="图片预览区", width=40, height=7)
        self.img_label_name.config(text="未选择图片", fg="#666")
        self.status_label.config(text="已清除图片")

    def bind_window_countdown(self):
        def _worker():
            for i in (3, 2, 1):
                self.status_label.config(text=f"请在 {i} 秒内点击目标聊天窗口...")
                time.sleep(1)
            hwnd = win32gui.GetForegroundWindow()
            title = win32gui.GetWindowText(hwnd) or f"句柄 {hwnd}"
            self.target_hwnd = hwnd
            self.bind_status.config(text=f"已绑定：{title[:18]}", fg="#0a7d32")
            self.status_label.config(text=f"已绑定目标窗口：{title}")

        threading.Thread(target=_worker, daemon=True).start()

    def unbind_window(self):
        self.target_hwnd = None
        self.bind_status.config(text="未绑定（将倒计时后发给当前鼠标焦点窗口）", fg="#666")
        self.status_label.config(text="已解除窗口绑定")

    def start_send(self):
        text = self.text_box.get("1.0", tk.END).strip()
        if not self.image_path and not text:
            messagebox.showwarning("提示", "请先上传图片或输入话术内容。")
            return

        self.send_btn.config(state="disabled")
        threading.Thread(target=self._send_worker, args=(self.image_path, text), daemon=True).start()

    def _send_worker(self, img_path, text):
        try:
            delay = float(self.delay_var.get())
            if self.target_hwnd and win32gui.IsWindow(self.target_hwnd):
                win32gui.SetForegroundWindow(self.target_hwnd)
                time.sleep(0.25)
            else:
                self.status_label.config(text=f"请在 {delay:.1f} 秒内点一下目标输入框...")
                time.sleep(delay)

            # 1. 发送图片
            if img_path:
                self.status_label.config(text="正在粘贴图片...")
                copy_image_to_clipboard(img_path)
                time.sleep(0.1)
                pyautogui.hotkey("ctrl", "v")
                time.sleep(0.45)  # 给聊天框留出渲染图片的时间

            # 2. 发送文字
            if text:
                self.status_label.config(text="正在粘贴话术...")
                pyperclip.copy(text)
                time.sleep(0.1)
                pyautogui.hotkey("ctrl", "v")
                time.sleep(0.2)

            # 3. 回车发送
            if self.auto_enter.get():
                pyautogui.press("enter")
                self.status_label.config(text="发送完成")
            else:
                self.status_label.config(text="已粘贴到输入框（未自动回车）")
        except Exception as e:
            self.status_label.config(text=f"发送出错：{e}")
        finally:
            self.root.after(0, lambda: self.send_btn.config(state="normal"))


if __name__ == "__main__":
    root = tk.Tk()
    app = QuickImageTextSender(root)
    root.mainloop()
