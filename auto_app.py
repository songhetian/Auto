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

# 性能优化配置
pyautogui.PAUSE = 0.05  
pyautogui.FAILSAFE = True 

CONFIG_FILE = "config_rpa.json"

class AutoSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("自动化脚本营销助手 v3.4 (RPA Edition)")
        self.root.geometry("1200x850")

        # 数据变量
        self.excel_path = tk.StringVar()
        self.customer_col = tk.StringVar(value="客户名称")
        self.content_col = tk.StringVar(value="发送消息内容")
        self.status_col = tk.StringVar(value="发送状态")
        
        # 统一消息功能变量
        self.use_universal_msg = tk.BooleanVar(value=False)
        self.is_running = False

        self.screenshot_dir = "screenshots"
        if not os.path.exists(self.screenshot_dir):
            os.makedirs(self.screenshot_dir)

        self.setup_ui()
        self.load_config() 
        self.refresh_image_list()

    def setup_ui(self):
        main_paned = ttk.Panedwindow(self.root, orient=tk.HORIZONTAL)
        main_paned.pack(fill=tk.BOTH, expand=True)

        # --- 左侧面板 (配置与日志) ---
        left_panel = ttk.Frame(main_paned, padding="10")
        main_paned.add(left_panel, weight=1)

        ttk.Label(left_panel, text="1. 基础配置", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W, pady=(0,5))
        
        # Excel 选择
        f_excel = ttk.Frame(left_panel)
        f_excel.pack(fill=tk.X, pady=2)
        ttk.Entry(f_excel, textvariable=self.excel_path).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(f_excel, text="浏览", command=self.browse_excel).pack(side=tk.RIGHT, padx=2)

        # 列名配置
        f_cols = ttk.Frame(left_panel)
        f_cols.pack(fill=tk.X, pady=5)
        cols = [("搜索列:", self.customer_col), ("内容列:", self.content_col), ("状态列:", self.status_col)]
        for lbl, var in cols:
            row = ttk.Frame(f_cols)
            row.pack(fill=tk.X, pady=1)
            ttk.Label(row, text=lbl, width=8).pack(side=tk.LEFT)
            ttk.Entry(row, textvariable=var).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 统一消息开关与编辑区
        ttk.Separator(left_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Checkbutton(left_panel, text="启用统一发送内容 (覆盖 Excel)", variable=self.use_universal_msg, command=self.toggle_universal_msg).pack(anchor=tk.W)
        
        self.universal_msg_text = tk.Text(left_panel, height=5, font=('Arial', 10), state=tk.DISABLED, bg="#eee")
        self.universal_msg_text.pack(fill=tk.X, pady=5)
        self.universal_msg_text.insert("1.0", "您好！这是统一发送的消息内容。")

        ttk.Label(left_panel, text="2. 执行日志", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W, pady=(15,5))
        self.log_text = tk.Text(left_panel, height=20, state=tk.DISABLED, bg="#f8f9fa", font=('Consolas', 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.btn_run = ttk.Button(left_panel, text="🚀 开始运行 RPA 任务", command=self.start_task_thread)
        self.btn_run.pack(fill=tk.X, pady=10)

        # --- 右侧面板 (脚本与截图库) ---
        right_panel = ttk.Frame(main_paned, padding="10")
        main_paned.add(right_panel, weight=2)

        ttk.Label(right_panel, text="3. 自动化脚本编辑器 (已开启自动保存)", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W)
        
        helper = ttk.Frame(right_panel)
        helper.pack(fill=tk.X, pady=5)
        cmds = [
            ("模糊找窗", 'FOCUS "千牛"'), ("组合键", 'HOTKEY ctrl, f'), 
            ("输入搜索", 'INPUT {customer}'), ("输入内容", 'INPUT {content}'),
            ("回车/Enter", 'PRESS enter'), ("强制等待", 'WAIT 1.0')
        ]
        for name, val in cmds:
            ttk.Button(helper, text=name, width=9, command=lambda v=val: self.insert_script(v)).pack(side=tk.LEFT, padx=1)

        self.script_editor = tk.Text(right_panel, height=22, font=('Consolas', 11), undo=True)
        self.script_editor.pack(fill=tk.X, pady=5)
        self.script_editor.bind("<KeyRelease>", lambda e: self.save_config())

        # 下半部分：截图管理库
        ttk.Separator(right_panel, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=10)
        ttk.Label(right_panel, text="4. 截图管理库", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W)

        lib_frame = ttk.Frame(right_panel)
        lib_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        lib_left = ttk.Frame(lib_frame)
        lib_left.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.img_listbox = tk.Listbox(lib_left, height=8)
        self.img_listbox.pack(fill=tk.BOTH, expand=True)
        self.img_listbox.bind('<<ListboxSelect>>', self.on_image_select)

        btn_bar = ttk.Frame(lib_left)
        btn_bar.pack(fill=tk.X, pady=5)
        ttk.Button(btn_bar, text="立即截图", command=self.start_snipping).pack(side=tk.LEFT, padx=1)
        ttk.Button(btn_bar, text="刷新库", command=self.refresh_image_list).pack(side=tk.LEFT, padx=1)
        ttk.Button(btn_bar, text="插入指令", command=self.insert_img_cmd).pack(side=tk.LEFT, padx=1)
        ttk.Button(btn_bar, text="重命名", command=self.rename_image).pack(side=tk.LEFT, padx=1)
        ttk.Button(btn_bar, text="删除图片", command=self.delete_image).pack(side=tk.LEFT, padx=1)

        self.preview_frame = ttk.LabelFrame(lib_frame, text="图片预览", padding=5)
        self.preview_frame.pack(side=tk.RIGHT, padx=(10, 0), fill=tk.BOTH)
        self.preview_label = ttk.Label(self.preview_frame, text="未选择图片", width=35, anchor="center")
        self.preview_label.pack(fill=tk.BOTH, expand=True)

    # --- 配置持久化 ---
    def save_config(self):
        config = {
            "excel_path": self.excel_path.get(),
            "customer_col": self.customer_col.get(),
            "content_col": self.content_col.get(),
            "status_col": self.status_col.get(),
            "use_universal": self.use_universal_msg.get(),
            "universal_msg": self.universal_msg_text.get("1.0", tk.END).strip(),
            "script": self.script_editor.get("1.0", tk.END).strip()
        }
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(config, f, ensure_ascii=False, indent=4)
        except: pass

    def load_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                    config = json.load(f)
                    self.excel_path.set(config.get("excel_path", ""))
                    self.customer_col.set(config.get("customer_col", "客户名称"))
                    self.content_col.set(config.get("content_col", "发送消息内容"))
                    self.status_col.set(config.get("status_col", "发送状态"))
                    self.use_universal_msg.set(config.get("use_universal", False))
                    self.universal_msg_text.delete("1.0", tk.END)
                    self.universal_msg_text.insert("1.0", config.get("universal_msg", "您好！这是统一消息内容。"))
                    self.script_editor.delete("1.0", tk.END)
                    self.script_editor.insert("1.0", config.get("script", "# 默认脚本内容..."))
                    self.toggle_universal_msg()
            except: pass

    def toggle_universal_msg(self):
        if self.use_universal_msg.get():
            self.universal_msg_text.config(state=tk.NORMAL, bg="white")
        else:
            self.universal_msg_text.config(state=tk.DISABLED, bg="#eee")
        self.save_config()

    def log(self, message):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"[{time.strftime('%H:%M:%S')}] {message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def browse_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path: self.excel_path.set(path); self.save_config()

    def insert_script(self, text):
        self.script_editor.insert(tk.INSERT, text + "\n"); self.save_config()

    def refresh_image_list(self):
        self.img_listbox.delete(0, tk.END)
        if os.path.exists(self.screenshot_dir):
            for f in sorted(os.listdir(self.screenshot_dir)):
                if f.lower().endswith(('.png', '.jpg', '.jpeg')):
                    self.img_listbox.insert(tk.END, f)

    def on_image_select(self, event):
        selection = self.img_listbox.curselection()
        if selection:
            img_name = self.img_listbox.get(selection[0])
            path = os.path.join(self.screenshot_dir, img_name)
            try:
                img = Image.open(path); img.thumbnail((250, 180))
                photo = ImageTk.PhotoImage(img)
                self.preview_label.config(image=photo, text=""); self.preview_label.image = photo
            except: self.preview_label.config(image='', text="不支持预览")

    def insert_img_cmd(self):
        selection = self.img_listbox.curselection()
        if selection: self.insert_script(f'CLICK_IMG "{self.img_listbox.get(selection[0])}"')

    def rename_image(self):
        selection = self.img_listbox.curselection()
        if not selection: return
        old_name = self.img_listbox.get(selection[0])
        new_name = simpledialog.askstring("重命名", "新文件名:", initialvalue=old_name)
        if new_name:
            if not new_name.lower().endswith(('.png', '.jpg', '.jpeg')): new_name += ".png"
            os.rename(os.path.join(self.screenshot_dir, old_name), os.path.join(self.screenshot_dir, new_name))
            self.refresh_image_list()

    def delete_image(self):
        selection = self.img_listbox.curselection()
        if selection and messagebox.askyesno("确认", "确定删除该图片吗？"):
            os.remove(os.path.join(self.screenshot_dir, self.img_listbox.get(selection[0])))
            self.refresh_image_list(); self.preview_label.config(image='', text="未选择图片")

    def start_snipping(self):
        self.root.withdraw(); time.sleep(0.3)
        snipper = SnippingTool(); self.root.wait_window(snipper.top)
        if snipper.rect:
            x1, y1, x2, y2 = snipper.rect
            img = ImageGrab.grab(bbox=(x1, y1, x2, y2))
            name = f"ui_{int(time.time())}.png"
            img.save(os.path.join(self.screenshot_dir, name))
            self.refresh_image_list()
        self.root.deiconify()

    # --- 执行引擎 ---
    def start_task_thread(self):
        if self.is_running: return
        if not self.excel_path.get(): messagebox.showwarning("提示", "请选择 Excel 文件"); return
        self.save_config(); self.is_running = True
        self.btn_run.config(state=tk.DISABLED, text="🚀 正在运行...")
        threading.Thread(target=self.run_engine, daemon=True).start()

    def run_engine(self):
        success_count = fail_count = 0
        try:
            df = pd.read_excel(self.excel_path.get())
            for col in [self.customer_col.get(), self.content_col.get(), self.status_col.get()]:
                if col in df.columns: df[col] = df[col].astype(str).replace('nan', '')
            if self.status_col.get() not in df.columns: df[self.status_col.get()] = ""
            
            script_lines = self.script_editor.get("1.0", tk.END).splitlines()
            u_msg = self.universal_msg_text.get("1.0", tk.END).strip()
            use_u = self.use_universal_msg.get()

            self.log("🏁 任务启动...")
            for index, row in df.iterrows():
                if not self.is_running: break
                if str(row[self.status_col.get()]) == "成功": continue
                customer, content = str(row[self.customer_col.get()]), (u_msg if use_u else str(row[self.content_col.get()]))
                if not customer or customer.lower() == 'nan': continue
                
                self.log(f"▶️ [{index+1}] 正在处理: {customer}")
                try:
                    self.execute_script(script_lines, customer, content)
                    df.at[index, self.status_col.get()] = "成功"; success_count += 1
                except Exception as e:
                    self.log(f"❌ 出错: {e}"); df.at[index, self.status_col.get()] = f"失败: {e}"; fail_count += 1
                
                try: df.to_excel(self.excel_path.get(), index=False)
                except: pass

            self.log(f"🏁 任务总结。成功: {success_count}, 失败: {fail_count}")
            messagebox.showinfo("任务完成", f"执行完毕！\n\n成功: {success_count} 个\n失败: {fail_count} 个")
        except Exception as e:
            self.log(f"致命错误: {e}"); messagebox.showerror("错误", f"程序异常终止: {e}")
        finally:
            self.is_running = False; self.btn_run.config(state=tk.NORMAL, text="🚀 开始运行 RPA 任务")

    def execute_script(self, lines, customer, content):
        for line in lines:
            line = line.strip()
            if not line or line.startswith("#"): continue
            line = line.replace("{customer}", customer).replace("{content}", content)
            
            parts = line.split(maxsplit=1)
            cmd = parts[0].upper()
            args = (parts[1] if len(parts) > 1 else "").strip('"\'')

            if cmd == "FOCUS":
                pattern = args
                target_win = None
                all_titles = []
                for win in gw.getAllWindows():
                    if not win.title: continue
                    all_titles.append(win.title)
                    if re.search(pattern, win.title, re.IGNORECASE):
                        target_win = win; break
                
                if target_win:
                    if target_win.isMinimized: target_win.restore()
                    target_win.activate(); time.sleep(0.4)
                else:
                    self.log(f"    ⚠️ 未找到标题匹配 '{pattern}' 的窗口")
                    self.log(f"    (当前可见窗口前5个: {all_titles[:5]})")
            
            elif cmd == "WAIT" or cmd == "DELAY": time.sleep(float(args))
            elif cmd == "HOTKEY": pyautogui.hotkey(*[k.strip() for k in args.split(',')])
            elif cmd == "PRESS": pyautogui.press(args)
            elif cmd == "INPUT": pyperclip.copy(args); pyautogui.hotkey('ctrl', 'v')
            elif cmd == "CLICK": 
                c = [i.strip() for i in args.split(',')]; pyautogui.click(int(c[0]), int(c[1]))
            elif cmd == "CLICK_IMG":
                path = os.path.join(self.screenshot_dir, args); loc = None
                for _ in range(3):
                    loc = pyautogui.locateCenterOnScreen(path, confidence=0.8); 
                    if loc: break
                    time.sleep(0.5)
                if loc: pyautogui.click(loc)
                else: raise Exception(f"找不到图: {args}")

class SnippingTool:
    def __init__(self):
        self.top = tk.Toplevel()
        self.top.attributes("-alpha", 0.3, "-fullscreen", True, "-topmost", True)
        self.canvas = tk.Canvas(self.top, cursor="cross", bg="grey"); self.canvas.pack(fill=tk.BOTH, expand=True)
        self.rect = None
        self.canvas.bind("<ButtonPress-1>", self.on_press); self.canvas.bind("<B1-Motion>", self.on_drag); self.canvas.bind("<ButtonRelease-1>", self.on_release)
    def on_press(self, e): self.sx, self.sy = e.x, e.y; self.curr = self.canvas.create_rectangle(e.x, e.y, e.x, e.y, outline='red', width=2)
    def on_drag(self, e): self.canvas.coords(self.curr, self.sx, self.sy, e.x, e.y)
    def on_release(self, e): self.rect = (min(self.sx, e.x), min(self.sy, e.y), max(self.sx, e.x), max(self.sy, e.y)); self.top.destroy()

if __name__ == "__main__":
    root = tk.Tk(); app = AutoSenderApp(root); root.mainloop()
