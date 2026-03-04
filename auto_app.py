import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pandas as pd
import pyautogui
import pyperclip
import time
import os
import threading
import pygetwindow as gw
import re
import json
import gc
from PIL import Image, ImageTk, ImageGrab
import winsound
import ctypes
from ctypes import wintypes

# 尝试导入 OpenCV
try:
    import cv2
    import numpy
    HAS_OPENCV = True
except ImportError:
    HAS_OPENCV = False

# 性能优化配置
pyautogui.PAUSE = 0.05  
pyautogui.FAILSAFE = True 

CONFIG_FILE = "config_rpa.json"

# --- 全局热键监听线程 (Windows专用) ---
class GlobalHotkeyListener(threading.Thread):
    def __init__(self, hotkeys_map):
        super().__init__(daemon=True)
        self.hotkeys_map = hotkeys_map # { id: (vk, callback) }
        self.user32 = ctypes.windll.user32

    def run(self):
        # 注册热键
        for hid, (vk, _) in self.hotkeys_map.items():
            if not self.user32.RegisterHotKey(None, hid, 0, vk):
                print(f"无法注册热键 ID:{hid}")
        
        try:
            msg = wintypes.MSG()
            while self.user32.GetMessageW(ctypes.byref(msg), None, 0, 0) != 0:
                if msg.message == 0x0312: # WM_HOTKEY
                    hid = msg.wParam
                    if hid in self.hotkeys_map:
                        _, callback = self.hotkeys_map[hid]
                        callback()
                self.user32.TranslateMessage(ctypes.byref(msg))
                self.user32.DispatchMessageW(ctypes.byref(msg))
        finally:
            for hid in self.hotkeys_map:
                self.user32.UnregisterHotKey(None, hid)

# --- 增强型搜索下拉框组件 ---
class SearchableCombobox(ttk.Entry):
    def __init__(self, master, **kwargs):
        self.all_values = []
        self.var = kwargs.get('textvariable') or tk.StringVar()
        super().__init__(master, textvariable=self.var)
        self.popup = None
        self.listbox = None
        self.bind('<KeyRelease>', self.on_key_release)
        self.bind('<FocusOut>', self.on_focus_out)
        self.bind('<Down>', lambda e: self.show_popup())
        self.bind('<Return>', self.on_enter_press)

    def set_all_values(self, values):
        self.all_values = [str(v) for v in values]

    def on_key_release(self, event):
        if event.keysym in ('Up', 'Down', 'Return', 'Escape', 'Tab'): return
        val = self.var.get().lower()
        if not val: self.hide_popup(); return
        matches = [i for i in self.all_values if val in str(i).lower()]
        if not matches:
            for item in self.all_values:
                item_str = str(item).lower()
                initials = "".join([w[0] for w in re.findall(r'[\u4e00-\u9fa5]|[a-zA-Z0-9]+', item_str)])
                if val in initials.lower(): matches.append(item)
        if matches: self.show_popup(matches)
        else: self.hide_popup()

    def show_popup(self, values=None):
        if values is None or isinstance(values, tk.Event): values = self.all_values
        if not values: return
        if not self.popup:
            self.popup = tk.Toplevel(self.master)
            self.popup.wm_overrideredirect(True)
            self.popup.wm_attributes("-topmost", True)
            self.listbox = tk.Listbox(self.popup, font=('Arial', 10), background="white", selectbackground="#0078d7", relief=tk.FLAT, bd=1)
            self.listbox.pack(fill=tk.BOTH, expand=True)
            self.listbox.bind("<ButtonRelease-1>", self.on_list_select)
        x = self.winfo_rootx(); y = self.winfo_rooty() + self.winfo_height(); w = self.winfo_width(); h = min(len(values) * 20 + 2, 200)
        self.popup.wm_geometry(f"{w}x{h}+{x}+{y}")
        self.listbox.delete(0, tk.END)
        for v in values: self.listbox.insert(tk.END, v)
        self.popup.deiconify()

    def hide_popup(self):
        if self.popup: self.popup.withdraw()

    def on_enter_press(self, event):
        if self.popup and self.popup.winfo_viewable():
            if self.listbox.size() > 0:
                val = self.listbox.get(0); self.var.set(val); self.icursor(tk.END); self.hide_popup(); return "break"

    def on_list_select(self, event):
        if self.listbox.curselection():
            val = self.listbox.get(self.listbox.curselection()); self.var.set(val); self.icursor(tk.END); self.hide_popup()

    def on_focus_out(self, event): self.after(200, self.hide_popup)

class AutoSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("自动化脚本营销助手 v6.8 (RPA Edition)")
        self.root.geometry("1250x900")

        # 数据变量
        self.excel_path = tk.StringVar()
        self.customer_col = tk.StringVar(value="客户名称")
        self.content_col = tk.StringVar(value="") 
        self.status_col = tk.StringVar(value="执行状态")
        self.start_row = tk.StringVar(value="1") # 默认起始行
        self.end_row = tk.StringVar(value="")    # 默认结束行 (空为全部)
        self.script_presets = {} 
        self.current_preset = tk.StringVar(value="默认脚本")
        
        # 控制变量
        self.is_running = False
        self.is_paused = False
        self.engine_busy = False 
        self.last_focus_region = None # 记录最近一次聚焦的窗口区域 (x, y, w, h)
        self.pause_on_error = tk.BooleanVar(value=True)
        self.use_universal_msg = tk.BooleanVar(value=False)
        self.auto_minimize = tk.BooleanVar(value=True)
        self.always_on_top = tk.BooleanVar(value=False)
        self.skip_success = tk.BooleanVar(value=True) # 默认跳过已成功的行
        self.monitor_unread = tk.BooleanVar(value=False)
        self.unread_img_path = tk.StringVar()
        self.confidence_val = tk.DoubleVar(value=0.8)
        self.monitor_photo_refs = [] 

        self.screenshot_dir = "screenshots"
        if not os.path.exists(self.screenshot_dir): os.makedirs(self.screenshot_dir)

        self.setup_ui()
        self.load_config() 
        self.refresh_image_list()
        
        # --- 开启全局热键监听 (F9=0x78, F10=0x79) ---
        self.hotkey_listener = GlobalHotkeyListener({
            9: (0x78, self.toggle_pause), 
            10: (0x79, self.stop_task)
        })
        self.hotkey_listener.start()

    def log(self, message, tag="info"):
        def _append():
            if not hasattr(self, 'log_text'): return
            self.log_text.config(state=tk.NORMAL)
            self.log_text.insert(tk.END, f"[{time.strftime('%H:%M:%S')}] ", "info")
            self.log_text.insert(tk.END, f"{message}\n", tag)
            
            # 限制行数防止内存泄露 (2000+次运行时极其重要)
            line_count = int(self.log_text.index('end-1c').split('.')[0])
            if line_count > 1000:
                self.log_text.delete("1.0", "200.0") # 删除前200行
                
            self.log_text.see(tk.END); self.log_text.config(state=tk.DISABLED)
        self.root.after(0, _append)

    def clear_log(self):
        def _clear():
            if not hasattr(self, 'log_text'): return
            self.log_text.config(state=tk.NORMAL); self.log_text.delete("1.0", tk.END); self.log_text.config(state=tk.DISABLED)
        self.root.after(0, _clear)

    def setup_ui(self):
        style = ttk.Style()
        style.configure("Header.TLabel", font=('Helvetica', 10, 'bold'), foreground="#2c3e50")
        main_paned = ttk.Panedwindow(self.root, orient=tk.HORIZONTAL); main_paned.pack(fill=tk.BOTH, expand=True)

        # --- 左侧面板 ---
        left_panel = ttk.Frame(main_paned, padding="10"); main_paned.add(left_panel, weight=1)
        header_f = ttk.Frame(left_panel); header_f.pack(fill=tk.X)
        ttk.Label(header_f, text="1. 数据源配置", style="Header.TLabel").pack(side=tk.LEFT)
        ttk.Checkbutton(header_f, text="窗口置顶", variable=self.always_on_top, command=self.toggle_on_top).pack(side=tk.RIGHT)

        f_excel = ttk.Frame(left_panel); f_excel.pack(fill=tk.X, pady=2)
        ttk.Entry(f_excel, textvariable=self.excel_path).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(f_excel, text="浏览", command=self.browse_excel, width=5).pack(side=tk.LEFT, padx=1)

        f_cols = ttk.Frame(left_panel); f_cols.pack(fill=tk.X, pady=5)
        for lbl, var, attr in [("搜索客户列:", self.customer_col, "combo_customer"), ("消息内容列:", self.content_col, "combo_content"), ("状态列(可选):", self.status_col, "combo_status")]:
            r = ttk.Frame(f_cols); r.pack(fill=tk.X, pady=1)
            ttk.Label(r, text=lbl, width=10).pack(side=tk.LEFT)
            c = SearchableCombobox(r, textvariable=var); c.pack(side=tk.LEFT, fill=tk.X, expand=True); setattr(self, attr, c)

        f_range = ttk.Frame(left_panel); f_range.pack(fill=tk.X, pady=5)
        ttk.Label(f_range, text="执行范围 (行):", width=12).pack(side=tk.LEFT)
        ttk.Entry(f_range, textvariable=self.start_row, width=8).pack(side=tk.LEFT)
        ttk.Label(f_range, text=" 至 ").pack(side=tk.LEFT)
        ttk.Entry(f_range, textvariable=self.end_row, width=8).pack(side=tk.LEFT)
        ttk.Button(f_range, text="清理已成功行", command=self.clean_success_rows, width=15).pack(side=tk.RIGHT, padx=5)

        ttk.Separator(left_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Checkbutton(left_panel, text="启用统一发送内容 (覆盖 Excel)", variable=self.use_universal_msg, command=self.toggle_universal_msg).pack(anchor=tk.W)
        self.universal_msg_text = tk.Text(left_panel, height=4, font=('Arial', 10), state=tk.DISABLED, bg="#eee"); self.universal_msg_text.pack(fill=tk.X, pady=5)

        ttk.Separator(left_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Label(left_panel, text="2. 精度与实时监测", style="Header.TLabel").pack(anchor=tk.W)
        f_conf = ttk.Frame(left_panel); f_conf.pack(fill=tk.X, pady=5)
        ttk.Scale(f_conf, from_=0.1, to=1.0, variable=self.confidence_val, orient=tk.HORIZONTAL, command=self.on_scale_move).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        self.lbl_conf_num = ttk.Label(f_conf, text="0.8"); self.lbl_conf_num.pack(side=tk.RIGHT)

        f_monitor_ctrl = ttk.Frame(left_panel); f_monitor_ctrl.pack(fill=tk.X, pady=5)
        ttk.Checkbutton(f_monitor_ctrl, text="开启监测", variable=self.monitor_unread).pack(side=tk.LEFT)
        ttk.Checkbutton(f_monitor_ctrl, text="自动隐藏", variable=self.auto_minimize).pack(side=tk.LEFT, padx=5)
        ttk.Checkbutton(f_monitor_ctrl, text="出错暂停", variable=self.pause_on_error).pack(side=tk.LEFT, padx=5)
        ttk.Button(f_monitor_ctrl, text="添加", command=self.add_unread_img, width=6).pack(side=tk.RIGHT, padx=1)
        ttk.Button(f_monitor_ctrl, text="清空", command=self.clear_unread_imgs, width=6).pack(side=tk.RIGHT, padx=1)
        
        self.monitor_canvas = tk.Canvas(left_panel, height=110, bg="#f8f9fa", highlightthickness=0); self.monitor_canvas.pack(fill=tk.X, pady=5)
        self.monitor_scroll_frame = ttk.Frame(self.monitor_canvas); self.monitor_canvas.create_window((0, 0), window=self.monitor_scroll_frame, anchor="nw")
        
        ttk.Label(left_panel, text="3. 运行日志 (F9暂停/继续, F10停止)", style="Header.TLabel").pack(anchor=tk.W, pady=(10,5))
        self.log_text = tk.Text(left_panel, height=12, state=tk.DISABLED, bg="#1e1e1e", fg="#d4d4d4", font=('Consolas', 9)); self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log_text.tag_config("info", foreground="#d4d4d4"); self.log_text.tag_config("success", foreground="#6a9955"); self.log_text.tag_config("error", foreground="#f44747", font=('Consolas', 9, 'bold'))

        self.progress = ttk.Progressbar(left_panel, orient=tk.HORIZONTAL, mode='determinate'); self.progress.pack(fill=tk.X, pady=(10, 0))
        self.progress_lbl = ttk.Label(left_panel, text="准备就绪"); self.progress_lbl.pack(anchor=tk.E)

        f_control = ttk.Frame(left_panel); f_control.pack(fill=tk.X, pady=5)
        self.btn_run = ttk.Button(f_control, text="启动脚本", command=self.start_task_thread); self.btn_run.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 2))
        self.btn_pause = ttk.Button(f_control, text="暂停", command=self.toggle_pause, state=tk.DISABLED, width=12); self.btn_pause.pack(side=tk.LEFT, padx=1)
        self.btn_stop = ttk.Button(f_control, text="停止", command=self.stop_task, state=tk.DISABLED, width=10); self.btn_stop.pack(side=tk.LEFT)

        # --- 右侧面板 ---
        right_panel = ttk.Frame(main_paned, padding="10"); main_paned.add(right_panel, weight=2)
        f_preset = ttk.Frame(right_panel); f_preset.pack(fill=tk.X, pady=(0, 5))
        self.preset_combo = ttk.Combobox(f_preset, textvariable=self.current_preset, state="readonly", width=15); self.preset_combo.pack(side=tk.LEFT, padx=2); self.preset_combo.bind("<<ComboboxSelected>>", self.on_preset_change)
        ttk.Button(f_preset, text="保存预设", command=self.save_preset).pack(side=tk.LEFT, padx=1)
        ttk.Button(f_preset, text="删除", command=self.delete_preset).pack(side=tk.LEFT, padx=1)

        for t, cmds in [("窗口/流控", [("激活窗口", 'FOCUS "标题"'), ("延时等待", 'WAIT 1.0'), ("等待图现", 'WAIT_IMG "a.png"')]), ("内容/输入", [("搜索(F)", 'HOTKEY ctrl, f'), ("搜索客户", 'INPUT {customer}'), ("输入内容", 'INPUT {content}'), ("粘贴文字", 'HOTKEY ctrl, v')]), ("按键/点击", [("回车键", 'PRESS enter'), ("Tab键", 'PRESS tab'), ("点击坐标", 'CLICK 500, 300'), ("寻找图片", 'CLICK_IMG "a.png"'), ("偏移点击", 'CLICK_IMG_OFFSET "a.png", 50, 0'), ("尝试点击", 'TRY_CLICK_IMG "a.png", 2.0')])]:
            gf = ttk.LabelFrame(right_panel, text=t, padding=5); gf.pack(fill=tk.X, pady=2)
            for n, v in cmds: ttk.Button(gf, text=n, command=lambda val=v: self.insert_script(val), width=12).pack(side=tk.LEFT, padx=2)

        self.script_editor = tk.Text(right_panel, height=15, font=('Consolas', 11), undo=True); self.script_editor.pack(fill=tk.X, pady=5); self.script_editor.bind("<KeyRelease>", lambda e: self.save_config())

        ttk.Separator(right_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Label(right_panel, text="4. 图像库", style="Header.TLabel").pack(anchor=tk.W)
        lib_f = ttk.Frame(right_panel); lib_f.pack(fill=tk.BOTH, expand=True, pady=5)
        lb_f = ttk.Frame(lib_f); lb_f.pack(side=tk.LEFT, fill=tk.Y)
        self.img_listbox = tk.Listbox(lb_f, height=10, width=30, font=('Arial', 10)); self.img_listbox.pack(fill=tk.BOTH, expand=True); self.img_listbox.bind('<<ListboxSelect>>', self.on_image_select)
        bt_f = ttk.Frame(lb_f); bt_f.pack(fill=tk.X, pady=5)
        ttk.Button(bt_f, text="立即截图", command=self.start_snipping, width=15).pack(side=tk.LEFT, padx=1)
        ttk.Button(bt_f, text="导入图片", command=self.import_image, width=15).pack(side=tk.LEFT, padx=1)
        ttk.Button(bt_f, text="删除图片", command=self.delete_image, width=15).pack(side=tk.LEFT, padx=1)

        self.preview_frame = ttk.LabelFrame(lib_f, text="图片预览", padding=5); self.preview_frame.pack(side=tk.LEFT, padx=(10, 0), fill=tk.BOTH, expand=True)
        self.preview_label = ttk.Label(self.preview_frame, text="请选择图片预览", anchor="center"); self.preview_label.pack(fill=tk.BOTH, expand=True)
        pv_f = ttk.Frame(self.preview_frame); pv_f.pack(fill=tk.X, pady=5)
        ttk.Button(pv_f, text="插入点击指令", command=self.insert_img_cmd).pack(side=tk.LEFT, padx=2, expand=True, fill=tk.X)
        ttk.Button(pv_f, text="插入等待指令", command=self.insert_wait_img_cmd).pack(side=tk.LEFT, padx=2, expand=True, fill=tk.X)
        ttk.Button(pv_f, text="插入尝试点击", command=self.insert_try_img_cmd).pack(side=tk.LEFT, padx=2, expand=True, fill=tk.X)
        ttk.Button(pv_f, text="设为监测图", command=self.add_unread_img).pack(side=tk.LEFT, padx=2, expand=True, fill=tk.X)

    def toggle_on_top(self): self.root.attributes("-topmost", self.always_on_top.get())
    def update_column_combos(self, cols): 
        for c in [self.combo_customer, self.combo_content, self.combo_status]: 
            if c: c.set_all_values(cols)

    def browse_excel(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")])
        if p:
            self.excel_path.set(p)
            try: df = pd.read_excel(p, nrows=1); self.update_column_combos(list(df.columns)); self.save_config()
            except Exception as e: messagebox.showerror("错误", f"读取Excel失败: {e}")

    def on_scale_move(self, val):
        r = round(float(val), 1); self.confidence_val.set(r); self.lbl_conf_num.config(text=f"{r:.1f}"); self.save_config()

    def update_monitor_display(self):
        for child in self.monitor_scroll_frame.winfo_children(): child.destroy()
        self.monitor_photo_refs = []
        imgs = [i.strip() for i in self.unread_img_path.get().split(',') if i.strip()]
        for name in imgs:
            path = os.path.join(self.screenshot_dir, name)
            if os.path.exists(path):
                try:
                    f = tk.Frame(self.monitor_scroll_frame, bg="#eee", padx=2, pady=2); f.pack(side=tk.LEFT, padx=4)
                    img = Image.open(path); img.thumbnail((70, 70)); ph = ImageTk.PhotoImage(img); self.monitor_photo_refs.append(ph)
                    tk.Label(f, image=ph, bg="white", bd=1, relief=tk.SOLID).pack()
                    tk.Button(f, text="X", bg="#ff4d4f", fg="white", font=('Arial', 8, 'bold'), command=lambda n=name: self.remove_monitor_img(n), relief=tk.FLAT, bd=0, cursor="hand2", width=2, height=1).place(x=52, y=0)
                except: pass
        self.monitor_scroll_frame.update_idletasks(); self.monitor_canvas.config(scrollregion=self.monitor_canvas.bbox("all"))

    def add_unread_img(self, img_name=None):
        if img_name is None:
            s = self.img_listbox.curselection()
            if s: img_name = self.img_listbox.get(s[0])
        if img_name:
            current = self.unread_img_path.get(); imgs = [i.strip() for i in current.split(',') if i.strip()]
            if img_name not in imgs: imgs.append(img_name); self.unread_img_path.set(",".join(imgs)); self.update_monitor_display(); self.save_config()
        else: messagebox.showwarning("提示", "请选择图片")

    def remove_monitor_img(self, name):
        current = self.unread_img_path.get(); imgs = [i.strip() for i in current.split(',') if i.strip()]
        if name in imgs: imgs.remove(name); self.unread_img_path.set(",".join(imgs)); self.update_monitor_display(); self.save_config()

    def clear_unread_imgs(self):
        if messagebox.askyesno("确认", "清空所有监测图?"): self.unread_img_path.set(""); self.update_monitor_display(); self.save_config()

    def toggle_universal_msg(self):
        if self.use_universal_msg.get(): self.universal_msg_text.config(state=tk.NORMAL, bg="white")
        else: self.universal_msg_text.config(state=tk.DISABLED, bg="#eee")
        self.save_config()

    def toggle_pause(self):
        if not self.is_running: return
        self.is_paused = not self.is_paused; self.update_pause_btn_ui()
        self.log("任务已暂停。" if self.is_paused else "任务已恢复...", "warn" if self.is_paused else "success")

    def update_pause_btn_ui(self):
        txt = "继续" if self.is_paused else "暂停"; self.root.after(0, lambda: self.btn_pause.config(text=txt))

    def stop_task(self): 
        if not self.is_running: return
        self.is_running = False; self.is_paused = False; self.log("正在停止任务...", "warn"); self.update_pause_btn_ui()
        self.btn_run.config(state=tk.NORMAL, text="启动脚本")
        self.btn_pause.config(state=tk.DISABLED); self.btn_stop.config(state=tk.DISABLED)

    def start_task_thread(self):
        if self.is_running: return
        if not self.excel_path.get(): messagebox.showwarning("提示", "未选择Excel"); return
        if self.use_universal_msg.get() and not self.universal_msg_text.get("1.0", tk.END).strip():
            messagebox.showerror("错误", "统一内容不能为空！"); return
        self.clear_log(); self.save_config(); self.is_running = True; self.is_paused = False
        self.btn_run.config(text="运行中...", state=tk.DISABLED); (self.root.iconify() if self.auto_minimize.get() else None)
        self.btn_pause.config(state=tk.NORMAL); self.update_pause_btn_ui(); self.btn_stop.config(state=tk.NORMAL)
        threading.Thread(target=self.run_engine, daemon=True).start()
        threading.Thread(target=self.run_realtime_monitor, daemon=True).start()

    def run_realtime_monitor(self):
        monitor_idx = 0
        while self.is_running:
            if self.monitor_unread.get() and self.unread_img_path.get() and not self.is_paused and not self.engine_busy:
                user_conf = float(self.confidence_val.get())
                monitor_imgs = [i.strip() for i in self.unread_img_path.get().split(',') if i.strip()]
                
                if monitor_imgs:
                    # 每次循环只检测一张图，防止长时间占用CPU
                    m_img = monitor_imgs[monitor_idx % len(monitor_imgs)]
                    monitor_idx += 1
                    
                    path = os.path.join(self.screenshot_dir, m_img)
                    if os.path.exists(path):
                        try:
                            # 增加 grayscale=True 提升速度
                            loc = pyautogui.locateOnScreen(path, confidence=user_conf, grayscale=True)
                            if loc:
                                # 再次确认，防止误报
                                time.sleep(0.1)
                                if pyautogui.locateOnScreen(path, confidence=user_conf, grayscale=True):
                                    self.is_paused = True; self.update_pause_btn_ui()
                                    self.log(f"实时监测触发: {m_img}", "error")
                                    self.root.after(0, self.root.deiconify)
                                    self.root.after(100, lambda img=m_img: messagebox.showwarning("监测触发", f"检测到: {img}\n任务已暂停。"))
                        except: pass
            time.sleep(0.5) 


    def run_engine(self):
        excel_file = self.excel_path.get(); customer_col_name = self.customer_col.get() or "客户名称"; content_col_name = self.content_col.get(); status_col_name = self.status_col.get() or "执行状态"
        try:
            df = pd.read_excel(excel_file)
            if status_col_name not in df.columns: df[status_col_name] = ""
            if customer_col_name not in df.columns:
                found = [c for c in df.columns if any(k in str(c) for k in ["客户", "名称"])]
                if found: customer_col_name = found[0]; self.customer_col.set(customer_col_name)
                else: raise Exception(f"Excel缺少搜索列: {customer_col_name}")
            
            # --- 核心修改: 行切片逻辑 ---
            try:
                start_idx = int(self.start_row.get()) if self.start_row.get().strip() else 1
                end_idx = int(self.end_row.get()) if self.end_row.get().strip() else len(df)
                # 转换成 0 索引并切片
                orig_df_len = len(df)
                df = df.iloc[max(0, start_idx-1):min(orig_df_len, end_idx)]
                self.log(f"📌 设置范围: 第{start_idx}行 至 第{end_idx}行 (总计 {len(df)} 客户)", "info")
            except: 
                self.log("⚠️ 范围解析失败，将执行全部数据", "error")
            
            for col in df.columns: df[col] = df[col].fillna('').astype(str)
            script_lines = self.script_editor.get("1.0", tk.END).splitlines(); u_msg, use_u = self.universal_msg_text.get("1.0", tk.END).strip(), self.use_universal_msg.get()
            self.log("任务开始执行", "bold"); total_rows = len(df); self.progress["maximum"] = total_rows
            for index, row in df.iterrows():
                if not self.is_running: break
                while self.is_paused:
                    if not self.is_running: break
                    time.sleep(0.1) # 提高暂停响应速度
                self.progress["value"] = index + 1; self.progress_lbl.config(text=f"进度: {index+1}/{total_rows}")
                if str(row.get(status_col_name, "")) == "成功": continue
                customer = str(row[customer_col_name]).strip()
                if not customer or customer.lower() == 'nan': continue
                row_content = str(row[content_col_name]).strip() if (content_col_name and content_col_name in df.columns) else ""
                content = u_msg if use_u else row_content
                if not self.is_running: break
                self.log(f"[{index+1}] 处理: {customer}")
                try:
                    self.execute_script(script_lines, customer, content); df.at[index, status_col_name] = "成功"; self.log("   ✅ 已完成", "success")
                except Exception as e:
                    err_msg = str(e)
                    self.log(f"   ❌ 出错: {err_msg}", "error"); df.at[index, status_col_name] = "失败"
                    # 出错后强制等待1秒，防止快速循环报错
                    time.sleep(1)
                    # 如果开启了出错暂停，则执行暂停逻辑
                    if self.pause_on_error.get():
                        self.is_paused = True
                        self.update_pause_btn_ui()
                        self.root.after(0, lambda m=err_msg, c=customer: messagebox.showerror("脚本执行出错", f"客户: {c}\n错误原因: {m}\n\n任务已暂停，请检查环境后点击【继续】。"))
                
                # 内存强制回收 (解决2000次卡死问题)
                gc.collect()
                
                # 散热机制：每200个客户额外休息10秒，让聊天软件喘口气
                if (index + 1) % 200 == 0:
                    self.log(f"--- 系统散热中，休息10秒 ---", "warn")
                    time.sleep(10)
                
                try: df.to_excel(excel_file, index=False)
                except: pass
            self.log("任务全部结束", "bold"); messagebox.showinfo("提示", "全部任务处理完毕")
        except Exception as e: self.log(f"致命错误: {e}", "error")
        finally:
            self.is_running = False
            self.root.after(0, lambda: self.btn_run.config(state=tk.NORMAL, text="启动脚本"))
            self.root.after(0, self.update_pause_btn_ui)
            self.root.after(0, lambda: self.btn_pause.config(state=tk.DISABLED))
            self.root.after(0, lambda: self.btn_stop.config(state=tk.DISABLED))

    def execute_script(self, lines, customer, content):
        user_conf = float(self.confidence_val.get())
        for line in lines:
            while self.is_paused: time.sleep(0.1)
            if not self.is_running: break
            line = line.strip()
            if not line or line.startswith("#"): continue
            self.log(f"   执行: {line[:30]}...", "info") # 实时预报指令内容
            line = line.replace("{customer}", customer).replace("{content}", content)
            parts = line.split(maxsplit=1); cmd = parts[0].upper(); args = (parts[1] if len(parts) > 1 else "").strip()
            if cmd == "FOCUS":
                args = args.strip('"\'')
                wins = gw.getAllWindows(); target = next((w for w in wins if w.title and re.search(args, w.title, re.IGNORECASE)), None)
                if target: 
                    (target.restore() if target.isMinimized else None)
                    target.activate()
                    # 存储该窗口的区域，以便后续找图加速
                    self.last_focus_region = (target.left, target.top, target.width, target.height)
                    time.sleep(0.6) # 给窗口渲染留出更多时间
                else:
                    self.last_focus_region = None
                    raise Exception(f"未找到包含标题 '{args}' 的窗口")
            elif cmd in ("WAIT", "DELAY"): time.sleep(float(args.strip('"\'')))
            elif cmd == "WAIT_IMG":
                img_name = args.strip('"\'')
                path = os.path.join(self.screenshot_dir, img_name); found = False
                start_t = time.time()
                self.engine_busy = True 
                try:
                    while time.time() - start_t < 3:
                        if not self.is_running or self.is_paused: break
                        try:
                            # 优先在上次聚焦的窗口内找图，如果找不到再全屏找（可选，这里先用窗口区域加速）
                            reg = self.last_focus_region
                            if pyautogui.locateOnScreen(path, confidence=user_conf, grayscale=True, region=reg): found = True; break
                        except: pass
                        time.sleep(0.1)
                finally:
                    self.engine_busy = False
                    dur = time.time() - start_t
                if not found: raise Exception(f"等待超时: {img_name} (耗时: {dur:.1f}秒)")
            elif cmd == "HOTKEY": pyautogui.hotkey(*[k.strip().strip('"\'') for k in args.split(',')])
            elif cmd == "PRESS": pyautogui.press(args.strip('"\''))
            elif cmd == "INPUT": 
                val = args.strip('"\'')
                pyperclip.copy(val)
                time.sleep(0.1)
                pyautogui.hotkey('ctrl', 'v')
                time.sleep(0.1)
            elif cmd == "CLICK": c = [i.strip().strip('"\'') for i in args.split(',')]; pyautogui.click(int(c[0]), int(c[1]))
            elif cmd == "MOVE": c = [i.strip().strip('"\'') for i in args.split(',')]; pyautogui.moveTo(int(c[0]), int(c[1]))
            elif cmd == "CLICK_IMG":
                img_name = args.strip('"\'')
                path = os.path.join(self.screenshot_dir, img_name); loc = None
                start_t = time.time()
                self.engine_busy = True 
                try:
                    reg = self.last_focus_region # 只在当前窗口内找，极其快速
                    while time.time() - start_t < 3:
                        loc = pyautogui.locateCenterOnScreen(path, confidence=user_conf, grayscale=True, region=reg)
                        if loc: break
                        time.sleep(0.1)
                finally:
                    self.engine_busy = False
                    dur = time.time() - start_t
                if loc: pyautogui.click(loc)
                else: 
                    # 找不到图，抛出异常，触发主循环跳转到下一个客户
                    raise Exception(f"未找到图: {img_name} (耗时: {dur:.1f}秒)")
            elif cmd == "TRY_CLICK_IMG":
                # TRY_CLICK_IMG "img.png", 2
                match = re.search(r'["\'](.+?)["\']\s*,\s*(-?\d+)', args)
                if not match: match = re.search(r'["\'](.+?)["\']', args)
                if match:
                    groups = match.groups(); img_name = groups[0]
                    t_limit = float(groups[1]) if len(groups) > 1 else 1.5
                    path = os.path.join(self.screenshot_dir, img_name); loc = None; start_t = time.time()
                    self.engine_busy = True
                    try:
                        while time.time() - start_t < t_limit:
                            loc = pyautogui.locateCenterOnScreen(path, confidence=user_conf, grayscale=True)
                            if loc: break
                            time.sleep(0.1)
                    finally: self.engine_busy = False
                    if loc: pyautogui.click(loc)
                    else: self.log(f"   ⚠️ 跳过(未找到): {img_name}", "info")
                else: raise Exception(f"TRY_CLICK_IMG 格式错误: {args}")
            elif cmd == "CLICK_IMG_OFFSET":
                match = re.search(r'["\'](.+?)["\']\s*,\s*(-?\d+)\s*,\s*(-?\d+)', args)
                if match:
                    img_name, dx, dy = match.groups()
                    path = os.path.join(self.screenshot_dir, img_name); loc = None
                    start_t = time.time()
                    self.engine_busy = True 
                    try:
                        reg = self.last_focus_region # 只在当前窗口内找
                        while time.time() - start_t < 3:
                            # 开启 grayscale=True 加速
                            loc = pyautogui.locateCenterOnScreen(path, confidence=user_conf, grayscale=True, region=reg)
                            if loc: break
                            time.sleep(0.1)
                    finally:
                        self.engine_busy = False
                        dur = time.time() - start_t
                    if loc: pyautogui.click(loc.x + int(dx), loc.y + int(dy))
                    else: raise Exception(f"未找到图: {img_name} (耗时: {dur:.1f}秒)")
                else: raise Exception(f"CLICK_IMG_OFFSET 格式错误: {args}")

    def on_preset_change(self, e=None):
        n = self.current_preset.get()
        if n in self.script_presets: self.script_editor.delete("1.0", tk.END); self.script_editor.insert("1.0", self.script_presets[n])

    def save_preset(self):
        n = simpledialog.askstring("保存预设", "名称:", initialvalue=self.current_preset.get())
        if n: self.script_presets[n] = self.script_editor.get("1.0", tk.END).strip(); self.current_preset.set(n); self.update_preset_combo(); self.save_config()

    def delete_preset(self):
        n = self.current_preset.get()
        if n != "默认脚本" and messagebox.askyesno("确认", "删除此预设?"): del self.script_presets[n]; self.current_preset.set("默认脚本"); self.on_preset_change(); self.update_preset_combo(); self.save_config()

    def update_preset_combo(self):
        names = sorted(list(self.script_presets.keys())); self.preset_combo['values'] = names if "默认脚本" in names else ["默认脚本"] + names

    def save_config(self):
        config = {"excel_path":self.excel_path.get(),"customer_col":self.customer_col.get(),"content_col":self.content_col.get(),"status_col":self.status_col.get(),"use_universal":self.use_universal_msg.get(),"universal_msg":self.universal_msg_text.get("1.0", tk.END).strip(),"presets":self.script_presets,"current_preset":self.current_preset.get(),"monitor_unread":self.monitor_unread.get(),"unread_img":self.unread_img_path.get(),"confidence":self.confidence_val.get(),"script":self.script_editor.get("1.0", tk.END).strip(),"auto_minimize":self.auto_minimize.get(),"always_on_top":self.always_on_top.get(), "pause_on_error": self.pause_on_error.get(), "start_row": self.start_row.get(), "end_row": self.end_row.get()}
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f: json.dump(config, f, ensure_ascii=False, indent=4)
        except: pass

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    c = json.load(f); self.excel_path.set(c.get("excel_path", ""))
                    if self.excel_path.get() and os.path.exists(self.excel_path.get()):
                        try: df = pd.read_excel(self.excel_path.get(), nrows=1); self.update_column_combos(list(df.columns))
                        except: pass
                    self.customer_col.set(c.get("customer_col", "客户名称")); self.content_col.set(c.get("content_col", "")); self.status_col.set(c.get("status_col", "执行状态")); self.use_universal_msg.set(c.get("use_universal", False)); self.universal_msg_text.delete("1.0", tk.END); self.universal_msg_text.insert("1.0", c.get("universal_msg", "您好！")); self.script_presets = c.get("presets", {"默认脚本": c.get("script", "# 脚本...")}); self.update_preset_combo(); self.current_preset.set(c.get("current_preset", "默认脚本")); self.monitor_unread.set(c.get("monitor_unread", False)); self.auto_minimize.set(c.get("auto_minimize", True)); self.always_on_top.set(c.get("always_on_top", False)); self.unread_img_path.set(c.get("unread_img", "")); self.confidence_val.set(c.get("confidence", 0.8)); self.lbl_conf_num.config(text=f"{self.confidence_val.get():.1f}"); self.pause_on_error.set(c.get("pause_on_error", True)); self.start_row.set(c.get("start_row", "1")); self.end_row.set(c.get("end_row", "")); self.toggle_universal_msg(); self.update_monitor_display(); self.on_preset_change(); self.toggle_on_top()
            except: pass

    def open_excel(self): (os.startfile(self.excel_path.get()) if os.path.exists(self.excel_path.get()) else None)

    def clean_success_rows(self):
        p = self.excel_path.get()
        if not p or not os.path.exists(p): messagebox.showwarning("提示", "未选择Excel文件"); return
        if not messagebox.askyesno("确认清理", "这会从Excel文件中物理删除所有状态为“成功”的行。\n确定要清理吗？(建议先备份)"): return
        
        try:
            df = pd.read_excel(p)
            status_col = self.status_col.get() or "执行状态"
            if status_col in df.columns:
                # 只保留非“成功”的行
                before_count = len(df)
                df = df[df[status_col].astype(str) != "成功"]
                after_count = len(df)
                
                df.to_excel(p, index=False)
                messagebox.showinfo("成功", f"清理完毕！\n已删除 {before_count - after_count} 行成功客户。\n剩余 {after_count} 行待处理。")
                self.log(f"清理已成功客户，剩余: {after_count}", "success")
            else:
                messagebox.showwarning("提示", f"Excel中未找到状态列: {status_col}")
        except Exception as e:
            messagebox.showerror("错误", f"清理失败: {e}")

    def insert_script(self, t): self.script_editor.insert(tk.INSERT, t + "\n"); self.save_config()
    def refresh_image_list(self): self.img_listbox.delete(0, tk.END); [self.img_listbox.insert(tk.END, f) for f in sorted(os.listdir(self.screenshot_dir)) if f.lower().endswith(('.png', '.jpg'))]
    def on_image_select(self, e):
        s = self.img_listbox.curselection()
        if s:
            p = os.path.join(self.screenshot_dir, self.img_listbox.get(s[0]))
            try: i = Image.open(p); i.thumbnail((500, 400)); ph = ImageTk.PhotoImage(i); self.preview_label.config(image=ph, text=""); self.preview_label.image = ph
            except: self.preview_label.config(image='', text="预览失败")
    def insert_img_cmd(self):
        s = self.img_listbox.curselection()
        if s: self.insert_script(f'CLICK_IMG "{self.img_listbox.get(s[0])}"')

    def insert_wait_img_cmd(self):
        s = self.img_listbox.curselection()
        if s: self.insert_script(f'WAIT_IMG "{self.img_listbox.get(s[0])}"')

    def insert_try_img_cmd(self):
        s = self.img_listbox.curselection()
        if s: self.insert_script(f'TRY_CLICK_IMG "{self.img_listbox.get(s[0])}", 2.0')

    def delete_image(self):
        s = self.img_listbox.curselection()
        if s and messagebox.askyesno("确认", "彻底删除此截图文件?"): 
            os.remove(os.path.join(self.screenshot_dir, self.img_listbox.get(s[0])))
            self.refresh_image_list()

    def start_snipping(self):
        self.root.withdraw(); time.sleep(0.3); sn = SnippingTool(); self.root.wait_window(sn.top)
        if sn.rect:
            img = ImageGrab.grab(bbox=(sn.rect[0], sn.rect[1], sn.rect[2], sn.rect[3]))
            name = f"ui_{int(time.time())}.png"; img.save(os.path.join(self.screenshot_dir, name)); self.refresh_image_list()
        self.root.deiconify()

    def import_image(self):
        p = filedialog.askopenfilename(filetypes=[("Images", "*.png *.jpg *.jpeg *.bmp")])
        if p:
            import shutil
            name = os.path.basename(p)
            target = os.path.join(self.screenshot_dir, name)
            if os.path.exists(target):
                name = f"imp_{int(time.time())}_{name}"
                target = os.path.join(self.screenshot_dir, name)
            try:
                shutil.copy(p, target)
                self.refresh_image_list()
                messagebox.showinfo("成功", f"图片已导入: {name}")
            except Exception as e:
                messagebox.showerror("错误", f"导入失败: {e}")

class SnippingTool:
    def __init__(self):
        self.top = tk.Toplevel(); self.top.attributes("-alpha", 0.3, "-fullscreen", True, "-topmost", True)
        self.canvas = tk.Canvas(self.top, cursor="cross", bg="grey"); self.canvas.pack(fill=tk.BOTH, expand=True); self.rect = None
        self.canvas.bind("<ButtonPress-1>", self.on_press); self.canvas.bind("<B1-Motion>", self.on_drag); self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.top.bind("<Escape>", lambda e: self.top.destroy())
    def on_press(self, e): self.sx, self.sy = e.x, e.y; self.curr = self.canvas.create_rectangle(e.x, e.y, e.x, e.y, outline='red', width=2)
    def on_drag(self, e): self.canvas.coords(self.curr, self.sx, self.sy, e.x, e.y)
    def on_release(self, e): self.rect = (min(self.sx, e.x), min(self.sy, e.y), max(self.sx, e.x), max(self.sy, e.y)); self.top.destroy()

if __name__ == "__main__":
    root = tk.Tk(); app = AutoSenderApp(root); root.mainloop()
