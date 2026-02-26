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
from PIL import Image, ImageTk, ImageGrab
import winsound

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

class AutoSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("自动化脚本营销助手 v4.5 (RPA Edition)")
        self.root.geometry("1200x850")

        # 数据变量
        self.excel_path = tk.StringVar()
        self.customer_col = tk.StringVar(value="客户名称")
        self.content_col = tk.StringVar(value="发送消息内容")
        self.status_col = tk.StringVar(value="发送状态")
        
        self.script_presets = {} 
        self.current_preset = tk.StringVar(value="默认脚本")

        self.use_universal_msg = tk.BooleanVar(value=False)
        self.is_running = False
        self.is_paused = False

        # 智能监控变量
        self.monitor_unread = tk.BooleanVar(value=False)
        self.unread_img_path = tk.StringVar()
        self.confidence_val = tk.DoubleVar(value=0.8)

        self.screenshot_dir = "screenshots"
        if not os.path.exists(self.screenshot_dir):
            os.makedirs(self.screenshot_dir)

        self.setup_ui()
        self.load_config() 
        self.refresh_image_list()

    def setup_ui(self):
        style = ttk.Style()
        style.configure("Header.TLabel", font=('Helvetica', 10, 'bold'), foreground="#2c3e50")
        
        main_paned = ttk.Panedwindow(self.root, orient=tk.HORIZONTAL)
        main_paned.pack(fill=tk.BOTH, expand=True)

        # --- 左侧面板 ---
        left_panel = ttk.Frame(main_paned, padding="10")
        main_paned.add(left_panel, weight=1)

        ttk.Label(left_panel, text="1. 基础配置", style="Header.TLabel").pack(anchor=tk.W, pady=(0,5))
        
        f_excel = ttk.Frame(left_panel); f_excel.pack(fill=tk.X, pady=2)
        ttk.Entry(f_excel, textvariable=self.excel_path).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(f_excel, text="浏览", command=self.browse_excel, width=5).pack(side=tk.LEFT, padx=1)
        ttk.Button(f_excel, text="查看", command=self.open_excel, width=5).pack(side=tk.LEFT, padx=1)

        f_cols = ttk.Frame(left_panel); f_cols.pack(fill=tk.X, pady=5)
        for lbl, var in [("搜索列:", self.customer_col), ("内容列:", self.content_col), ("状态列:", self.status_col)]:
            row = ttk.Frame(f_cols); row.pack(fill=tk.X, pady=1)
            ttk.Label(row, text=lbl, width=8).pack(side=tk.LEFT)
            ttk.Entry(row, textvariable=var).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 统一消息
        ttk.Separator(left_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Checkbutton(left_panel, text="启用统一发送内容 (覆盖 Excel)", variable=self.use_universal_msg, command=self.toggle_universal_msg).pack(anchor=tk.W)
        self.universal_msg_text = tk.Text(left_panel, height=4, font=('Arial', 10), state=tk.DISABLED, bg="#eee")
        self.universal_msg_text.pack(fill=tk.X, pady=5)

        # 智能监控
        ttk.Separator(left_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Label(left_panel, text="2. 红点监控与精度", style="Header.TLabel").pack(anchor=tk.W)
        
        f_conf = ttk.Frame(left_panel); f_conf.pack(fill=tk.X, pady=5)
        ttk.Label(f_conf, text="匹配精度:").pack(side=tk.LEFT)
        self.conf_scale = ttk.Scale(f_conf, from_=0.1, to=1.0, variable=self.confidence_val, orient=tk.HORIZONTAL, command=self.on_scale_move)
        self.conf_scale.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        self.lbl_conf_num = ttk.Label(f_conf, text="0.8")
        self.lbl_conf_num.pack(side=tk.RIGHT)

        f_monitor = ttk.Frame(left_panel); f_monitor.pack(fill=tk.X, pady=5)
        ttk.Checkbutton(f_monitor, text="开启红点监测", variable=self.monitor_unread).pack(side=tk.LEFT)
        ttk.Button(f_monitor, text="清空图", command=self.clear_unread_imgs, width=6).pack(side=tk.RIGHT, padx=1)
        ttk.Button(f_monitor, text="添加图", command=self.add_unread_img, width=6).pack(side=tk.RIGHT, padx=1)
        
        self.lbl_monitor_info = tk.Text(left_panel, height=2, font=('Arial', 8), bg="#f0f0f0", fg="grey", state=tk.DISABLED)
        self.lbl_monitor_info.pack(fill=tk.X)
        self.update_monitor_display()

        ttk.Label(left_panel, text="3. 执行日志", style="Header.TLabel").pack(anchor=tk.W, pady=(10,5))
        self.log_text = tk.Text(left_panel, height=15, state=tk.DISABLED, bg="#1e1e1e", fg="#d4d4d4", font=('Consolas', 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log_text.tag_config("info", foreground="#d4d4d4")
        self.log_text.tag_config("success", foreground="#6a9955")
        self.log_text.tag_config("error", foreground="#f44747", font=('Consolas', 9, 'bold'))
        self.log_text.tag_config("warn", foreground="#ce9178")
        self.log_text.tag_config("bold", foreground="#569cd6", font=('Consolas', 9, 'bold'))

        self.progress = ttk.Progressbar(left_panel, orient=tk.HORIZONTAL, mode='determinate')
        self.progress.pack(fill=tk.X, pady=(10, 0))
        self.progress_lbl = ttk.Label(left_panel, text="准备就绪")
        self.progress_lbl.pack(anchor=tk.E)

        f_control = ttk.Frame(left_panel); f_control.pack(fill=tk.X, pady=5)
        self.btn_run = ttk.Button(f_control, text="🚀 开始运行", command=self.start_task_thread)
        self.btn_run.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 2))
        self.btn_pause = ttk.Button(f_control, text="⏸ 暂停", command=self.toggle_pause, state=tk.DISABLED, width=10)
        self.btn_pause.pack(side=tk.LEFT, padx=1)
        self.btn_stop = ttk.Button(f_control, text="🛑 停止", command=self.stop_task, state=tk.DISABLED, width=8)
        self.btn_stop.pack(side=tk.LEFT)

        # --- 右侧面板 ---
        right_panel = ttk.Frame(main_paned, padding="10")
        main_paned.add(right_panel, weight=2)

        f_preset = ttk.Frame(right_panel); f_preset.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(f_preset, text="预设:", style="Header.TLabel").pack(side=tk.LEFT)
        self.preset_combo = ttk.Combobox(f_preset, textvariable=self.current_preset, state="readonly", width=15)
        self.preset_combo.pack(side=tk.LEFT, padx=2)
        self.preset_combo.bind("<<ComboboxSelected>>", self.on_preset_change)
        ttk.Button(f_preset, text="保存", command=self.save_preset, width=5).pack(side=tk.LEFT, padx=1)
        ttk.Button(f_preset, text="删除", command=self.delete_preset, width=5).pack(side=tk.LEFT, padx=1)

        helper1 = ttk.Frame(right_panel); helper1.pack(fill=tk.X, pady=2)
        cmds1 = [("找窗", 'FOCUS "标题"'), ("搜客", 'INPUT {customer}'), ("发信", 'INPUT {content}'), ("回车", 'PRESS enter'), ("Tab", 'PRESS tab')]
        for name, val in cmds1:
            ttk.Button(helper1, text=name, command=lambda v=val: self.insert_script(v), width=7).pack(side=tk.LEFT, padx=1)

        helper2 = ttk.Frame(right_panel); helper2.pack(fill=tk.X, pady=2)
        cmds2 = [("组合键", 'HOTKEY ctrl, v'), ("点击", 'CLICK 500, 300'), ("图点击", 'CLICK_IMG "a.png"'), ("等待", 'WAIT 1.0')]
        for name, val in cmds2:
            ttk.Button(helper2, text=name, command=lambda v=val: self.insert_script(v), width=8).pack(side=tk.LEFT, padx=1)

        self.script_editor = tk.Text(right_panel, height=22, font=('Consolas', 11), undo=True)
        self.script_editor.pack(fill=tk.X, pady=5)
        self.script_editor.bind("<KeyRelease>", lambda e: self.save_config())

        ttk.Separator(right_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Label(right_panel, text="4. 截图管理库", style="Header.TLabel").pack(anchor=tk.W)
        lib_frame = ttk.Frame(right_panel); lib_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        lib_left = ttk.Frame(lib_frame); lib_left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.img_listbox = tk.Listbox(lib_left, height=8); self.img_listbox.pack(fill=tk.BOTH, expand=True)
        self.img_listbox.bind('<<ListboxSelect>>', self.on_image_select)
        
        btn_bar = ttk.Frame(lib_left); btn_bar.pack(fill=tk.X, pady=5)
        for name, cmd in [("📸 截图", self.start_snipping), ("📁 目录", self.open_screenshot_dir), ("➕ 插入", self.insert_img_cmd), ("🗑️ 删除", self.delete_image)]:
            ttk.Button(btn_bar, text=name, command=cmd).pack(side=tk.LEFT, padx=1)

        self.preview_frame = ttk.LabelFrame(lib_frame, text="预览", padding=5)
        self.preview_frame.pack(side=tk.RIGHT, padx=(10, 0), fill=tk.BOTH)
        self.preview_label = ttk.Label(self.preview_frame, text="未选择", width=35, anchor="center")
        self.preview_label.pack(fill=tk.BOTH, expand=True)

    # --- 逻辑功能 ---
    def on_scale_move(self, val):
        rounded = round(float(val), 1)
        self.confidence_val.set(rounded)
        self.lbl_conf_num.config(text=f"{rounded:.1f}")
        self.save_config()

    def update_monitor_display(self):
        self.lbl_monitor_info.config(state=tk.NORMAL)
        self.lbl_monitor_info.delete("1.0", tk.END)
        self.lbl_monitor_info.insert("1.0", f"监测图: {self.unread_img_path.get() or '未设置'}")
        self.lbl_monitor_info.config(state=tk.DISABLED)

    def log(self, message, tag="info"):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"[{time.strftime('%H:%M:%S')}] ", "info")
        self.log_text.insert(tk.END, f"{message}\n", tag)
        self.log_text.see(tk.END); self.log_text.config(state=tk.DISABLED)

    def clear_log(self):
        self.log_text.config(state=tk.NORMAL); self.log_text.delete("1.0", tk.END); self.log_text.config(state=tk.DISABLED)

    def toggle_universal_msg(self):
        if self.use_universal_msg.get(): self.universal_msg_text.config(state=tk.NORMAL, bg="white")
        else: self.universal_msg_text.config(state=tk.DISABLED, bg="#eee")
        self.save_config()

    def add_unread_img(self):
        s = self.img_listbox.curselection()
        if s:
            new_img = self.img_listbox.get(s[0]); current = self.unread_img_path.get()
            if current:
                imgs = [i.strip() for i in current.split(',') if i.strip()]
                if new_img not in imgs: imgs.append(new_img); self.unread_img_path.set(",".join(imgs))
            else: self.unread_img_path.set(new_img)
            self.update_monitor_display(); self.save_config()
        else: messagebox.showwarning("提示", "请选中截图")

    def clear_unread_imgs(self):
        if messagebox.askyesno("确认", "确定要清空所有红点监测图吗？"):
            self.unread_img_path.set(""); self.update_monitor_display(); self.save_config()

    def toggle_pause(self):
        self.is_paused = not self.is_paused
        self.update_pause_btn_ui()
        if self.is_paused: self.log("⏸ 任务手动暂停。", "warn")
        else: self.log("▶ 继续执行任务...", "success")

    def update_pause_btn_ui(self):
        # 强制在主线程更新按钮文字
        self.root.after(0, lambda: self.btn_pause.config(text="▶ 继续" if self.is_paused else "⏸ 暂停"))

    def stop_task(self):
        self.is_running = False; self.is_paused = False; self.log("⏹️ 请求停止...", "warn")

    def start_task_thread(self):
        if self.is_running: return
        if not self.excel_path.get(): messagebox.showwarning("提示", "未选择Excel"); return
        self.save_config(); self.is_running = True; self.is_paused = False
        self.btn_run.config(state=tk.DISABLED); self.btn_pause.config(state=tk.NORMAL, text="⏸ 暂停")
        self.btn_stop.config(state=tk.NORMAL); threading.Thread(target=self.run_engine, daemon=True).start()

    def run_engine(self):
        excel_file, status_col_name = self.excel_path.get(), self.status_col.get()
        try:
            df = pd.read_excel(excel_file)
            for col in [self.customer_col.get(), self.content_col.get(), status_col_name]:
                if col in df.columns: df[col] = df[col].fillna('').astype(str)
                elif col == status_col_name: df[status_col_name] = ""
                else: raise Exception(f"Excel缺少列: {col}")
            
            script_lines = self.script_editor.get("1.0", tk.END).splitlines()
            u_msg, use_u = self.universal_msg_text.get("1.0", tk.END).strip(), self.use_universal_msg.get()
            self.clear_log(); self.log("🏁 任务启动...", "bold")
            total_rows = len(df); self.progress["maximum"] = total_rows
            
            while self.is_running:
                for index, row in df.iterrows():
                    while self.is_paused:
                        if not self.is_running: break
                        time.sleep(0.5)
                    if not self.is_running: break
                    
                    self.progress["value"] = index + 1; self.progress_lbl.config(text=f"进度: {index+1}/{total_rows}")
                    if str(row.get(status_col_name, "")) == "成功": continue
                    
                    customer, content = str(row[self.customer_col.get()]).strip(), (u_msg if use_u else str(row[self.content_col.get()]))
                    if not customer or customer.lower() == 'nan': continue
                    
                    # --- 改进的红点监测 ---
                    if self.monitor_unread.get() and self.unread_img_path.get():
                        user_conf = float(self.confidence_val.get())
                        if user_conf < 0.4: self.log("⚠️ 匹配精度过低，极易产生误报！", "warn")
                        
                        monitor_imgs = [i.strip() for i in self.unread_img_path.get().split(',') if i.strip()]
                        found_img = None
                        for m_img in monitor_imgs:
                            path = os.path.join(self.screenshot_dir, m_img)
                            if os.path.exists(path):
                                try:
                                    loc = pyautogui.locateOnScreen(path, confidence=user_conf) if HAS_OPENCV else pyautogui.locateOnScreen(path)
                                    if loc: found_img = m_img; break
                                except: pass
                        
                        if found_img:
                            self.log(f"🔔 [触发] 发现红点图: {found_img}，自动暂停。", "error")
                            for _ in range(3): winsound.Beep(1000, 400); time.sleep(0.1)
                            self.is_paused = True; self.update_pause_btn_ui()
                            self.root.after(0, lambda img=found_img: messagebox.showwarning("新消息", f"监测到红点图: {img}\n任务已暂停，请处理。"))
                            while self.is_paused:
                                if not self.is_running: break
                                time.sleep(0.5)
                    
                    if not self.is_running: break
                    self.log(f"▶️ [{index+1}] 处理: {customer}")
                    try:
                        self.execute_script(script_lines, customer, content)
                        df.at[index, status_col_name] = "成功"; self.log("   ✅ 发送完成", "success")
                    except Exception as e:
                        self.log(f"   ❌ 出错: {e}", "error"); df.at[index, status_col_name] = f"失败: {e}"
                    
                    try: df.to_excel(excel_file, index=False)
                    except: self.log("⚠️ Excel被占用,无法保存", "warn")
                
                # 跑完一遍后停止
                break
            
            self.log("🏁 任务结束", "bold"); messagebox.showinfo("提示", "任务处理完毕")
        except Exception as e: self.log(f"致命错误: {e}", "error")
        finally:
            self.is_running = False; self.btn_run.config(state=tk.NORMAL)
            self.btn_pause.config(state=tk.DISABLED, text="⏸ 暂停"); self.btn_stop.config(state=tk.DISABLED)

    def execute_script(self, lines, customer, content):
        user_conf = float(self.confidence_val.get())
        for line in lines:
            while self.is_paused: time.sleep(0.2)
            if not self.is_running: break
            line = line.strip()
            if not line or line.startswith("#"): continue
            line = line.replace("{customer}", customer).replace("{content}", content)
            parts = line.split(maxsplit=1); cmd = parts[0].upper(); args = (parts[1] if len(parts) > 1 else "").strip('"\'')
            
            if cmd == "FOCUS":
                target_win = None
                for win in gw.getAllWindows():
                    if win.title and re.search(args, win.title, re.IGNORECASE): target_win = win; break
                if target_win:
                    if target_win.isMinimized: target_win.restore()
                    target_win.activate(); time.sleep(0.4)
                else: self.log(f"    ⚠️ 未找到窗口: {args}", "warn")
            elif cmd == "WAIT" or cmd == "DELAY": time.sleep(float(args))
            elif cmd == "HOTKEY": pyautogui.hotkey(*[k.strip() for k in args.split(',')])
            elif cmd == "PRESS": pyautogui.press(args)
            elif cmd == "INPUT": pyperclip.copy(args); pyautogui.hotkey('ctrl', 'v')
            elif cmd == "CLICK": c = [i.strip() for i in args.split(',')]; pyautogui.click(int(c[0]), int(c[1]))
            elif cmd == "MOVE": c = [i.strip() for i in args.split(',')]; pyautogui.moveTo(int(c[0]), int(c[1]))
            elif cmd == "CLICK_IMG":
                path = os.path.join(self.screenshot_dir, args); loc = None
                for _ in range(3):
                    try:
                        loc = pyautogui.locateCenterOnScreen(path, confidence=user_conf) if HAS_OPENCV else pyautogui.locateCenterOnScreen(path)
                        if loc: break
                    except: pass
                    time.sleep(0.5)
                if loc: pyautogui.click(loc)
                else: raise Exception(f"未找到图: {args}")

    # 预设与辅助
    def on_preset_change(self, e=None):
        n = self.current_preset.get()
        if n in self.script_presets: self.script_editor.delete("1.0", tk.END); self.script_editor.insert("1.0", self.script_presets[n])

    def save_preset(self):
        n = simpledialog.askstring("保存", "名称:", initialvalue=self.current_preset.get())
        if n: self.script_presets[n] = self.script_editor.get("1.0", tk.END).strip(); self.current_preset.set(n); self.update_preset_combo(); self.save_config()

    def delete_preset(self):
        n = self.current_preset.get()
        if n != "默认脚本" and messagebox.askyesno("确认", "删除?"): del self.script_presets[n]; self.current_preset.set("默认脚本"); self.on_preset_change(); self.update_preset_combo(); self.save_config()

    def update_preset_combo(self):
        names = sorted(list(self.script_presets.keys())); self.preset_combo['values'] = names if "默认脚本" in names else ["默认脚本"] + names

    def save_config(self):
        config = {"excel_path":self.excel_path.get(),"customer_col":self.customer_col.get(),"content_col":self.content_col.get(),"status_col":self.status_col.get(),"use_universal":self.use_universal_msg.get(),"universal_msg":self.universal_msg_text.get("1.0", tk.END).strip(),"presets":self.script_presets,"current_preset":self.current_preset.get(),"monitor_unread":self.monitor_unread.get(),"unread_img":self.unread_img_path.get(),"confidence":self.confidence_val.get(),"script":self.script_editor.get("1.0", tk.END).strip()}
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f: json.dump(config, f, ensure_ascii=False, indent=4)
        except: pass

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    c = json.load(f); self.excel_path.set(c.get("excel_path", "")); self.customer_col.set(c.get("customer_col", "客户名称")); self.content_col.set(c.get("content_col", "发送消息内容")); self.status_col.set(c.get("status_col", "发送状态")); self.use_universal_msg.set(c.get("use_universal", False)); self.universal_msg_text.delete("1.0", tk.END); self.universal_msg_text.insert("1.0", c.get("universal_msg", "您好！")); self.script_presets = c.get("presets", {"默认脚本": c.get("script", "# 脚本...")}); self.update_preset_combo(); self.current_preset.set(c.get("current_preset", "默认脚本")); self.monitor_unread.set(c.get("monitor_unread", False)); self.unread_img_path.set(c.get("unread_img", "")); self.confidence_val.set(c.get("confidence", 0.8)); self.lbl_conf_num.config(text=f"{self.confidence_val.get():.1f}"); self.toggle_universal_msg(); self.update_monitor_display(); self.on_preset_change()
            except: pass

    def clear_log(self): self.log_text.config(state=tk.NORMAL); self.log_text.delete("1.0", tk.END); self.log_text.config(state=tk.DISABLED)
    def browse_excel(self): p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls")]); (self.excel_path.set(p) if p else None); self.save_config()
    def open_excel(self): (os.startfile(self.excel_path.get()) if os.path.exists(self.excel_path.get()) else None)
    def open_screenshot_dir(self): os.startfile(os.path.abspath(self.screenshot_dir))
    def insert_script(self, t): self.script_editor.insert(tk.INSERT, t + "\n"); self.save_config()
    def refresh_image_list(self): self.img_listbox.delete(0, tk.END); [self.img_listbox.insert(tk.END, f) for f in sorted(os.listdir(self.screenshot_dir)) if f.lower().endswith(('.png', '.jpg'))]
    def on_image_select(self, e):
        s = self.img_listbox.curselection()
        if s:
            p = os.path.join(self.screenshot_dir, self.img_listbox.get(s[0]))
            try: i = Image.open(p); i.thumbnail((250, 180)); ph = ImageTk.PhotoImage(i); self.preview_label.config(image=ph, text=""); self.preview_label.image = ph
            except: self.preview_label.config(image='', text="预览失败")
    def insert_img_cmd(self):
        s = self.img_listbox.curselection()
        if s: self.insert_script(f'CLICK_IMG "{self.img_listbox.get(s[0])}"')
    def delete_image(self):
        s = self.img_listbox.curselection()
        if s and messagebox.askyesno("确认", "删除?"): os.remove(os.path.join(self.screenshot_dir, self.img_listbox.get(s[0]))); self.refresh_image_list()
    def start_snipping(self):
        self.root.withdraw(); time.sleep(0.3); sn = SnippingTool(); self.root.wait_window(sn.top)
        if sn.rect:
            img = ImageGrab.grab(bbox=(sn.rect[0], sn.rect[1], sn.rect[2], sn.rect[3]))
            name = f"ui_{int(time.time())}.png"; img.save(os.path.join(self.screenshot_dir, name)); self.refresh_image_list()
        self.root.deiconify()

class SnippingTool:
    def __init__(self):
        self.top = tk.Toplevel(); self.top.attributes("-alpha", 0.3, "-fullscreen", True, "-topmost", True)
        self.canvas = tk.Canvas(self.top, cursor="cross", bg="grey"); self.canvas.pack(fill=tk.BOTH, expand=True); self.rect = None
        self.canvas.bind("<ButtonPress-1>", self.on_press); self.canvas.bind("<B1-Motion>", self.on_drag); self.canvas.bind("<ButtonRelease-1>", self.on_release)
    def on_press(self, e): self.sx, self.sy = e.x, e.y; self.curr = self.canvas.create_rectangle(e.x, e.y, e.x, e.y, outline='red', width=2)
    def on_drag(self, e): self.canvas.coords(self.curr, self.sx, self.sy, e.x, e.y)
    def on_release(self, e): self.rect = (min(self.sx, e.x), min(self.sy, e.y), max(self.sx, e.x), max(self.sy, e.y)); self.top.destroy()

if __name__ == "__main__":
    root = tk.Tk(); app = AutoSenderApp(root); root.mainloop()
