import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import pyautogui
import pyperclip
import time
import os
import threading
from PIL import Image, ImageTk, ImageGrab

# 性能优化配置
pyautogui.PAUSE = 0.02  # 缩短动作间的强制延迟（原默认0.1）
pyautogui.FAILSAFE = True # 鼠标移动到左上角可强制停止

class AutoSenderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("自动化营销助手")
        self.root.geometry("750x500")

        # 数据变量
        self.excel_path = tk.StringVar()
        self.customer_col = tk.StringVar(value="客户名称")
        self.content_col = tk.StringVar(value="发送消息内容")
        self.status_col = tk.StringVar(value="发送状态")
        self.selected_img_name = tk.StringVar()
        self.is_running = False

        self.screenshot_dir = "screenshots"
        if not os.path.exists(self.screenshot_dir):
            os.makedirs(self.screenshot_dir)

        self.setup_ui()
        self.refresh_image_list()

    def setup_ui(self):
        # 使用 PanedWindow 分割左右
        paned = ttk.Panedwindow(self.root, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        # --- 左侧：配置与控制 ---
        left_frame = ttk.Frame(paned, padding="10")
        paned.add(left_frame, weight=1)

        ttk.Label(left_frame, text="1. 选择数据源 (Excel)", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W, pady=(0,5))
        file_frame = ttk.Frame(left_frame)
        file_frame.pack(fill=tk.X, pady=5)
        ttk.Entry(file_frame, textvariable=self.excel_path).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(file_frame, text="浏览", command=self.browse_excel).pack(side=tk.RIGHT, padx=5)

        ttk.Label(left_frame, text="2. 配置参数", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W, pady=(10,5))
        col_frame = ttk.Frame(left_frame)
        col_frame.pack(fill=tk.X)

        # 简化列名配置，移除内容列
        fields = [
            ("检索列名:", self.customer_col), 
            ("内容列名:", self.content_col),
            ("状态回写列:", self.status_col)
        ]
        for label, var in fields:
            f = ttk.Frame(col_frame)
            f.pack(fill=tk.X, pady=2)
            ttk.Label(f, text=label, width=12).pack(side=tk.LEFT)
            ttk.Entry(f, textvariable=var).pack(side=tk.LEFT, fill=tk.X, expand=True)

        ttk.Label(left_frame, text="3. 执行日志", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W, pady=(15,5))
        self.log_text = tk.Text(left_frame, height=12, state=tk.DISABLED, bg="#f8f9fa", font=('Consolas', 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.btn_run = ttk.Button(left_frame, text="🚀 开始自动发送", command=self.start_task_thread)
        self.btn_run.pack(fill=tk.X, pady=10)

        # --- 右侧：截图库 ---
        right_frame = ttk.Frame(paned, padding="10")
        paned.add(right_frame, weight=1)

        ttk.Label(right_frame, text="截图库 (选择搜索目标)", font=('Helvetica', 10, 'bold')).pack(anchor=tk.W)

        # 截图库工具栏
        img_tools = ttk.Frame(right_frame)
        img_tools.pack(fill=tk.X, pady=5)
        ttk.Button(img_tools, text="立即截图", command=self.start_snipping).pack(side=tk.LEFT, padx=2)
        ttk.Button(img_tools, text="导入图片", command=self.import_image).pack(side=tk.LEFT, padx=2)
        ttk.Button(img_tools, text="刷新库", command=self.refresh_image_list).pack(side=tk.LEFT, padx=2)

        # 图片显示区域（带滚动条）
        canvas_frame = ttk.Frame(right_frame)
        canvas_frame.pack(fill=tk.BOTH, expand=True)

        self.img_listbox = tk.Listbox(canvas_frame, height=10)
        self.img_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.img_listbox.bind('<<ListboxSelect>>', self.on_image_select)

        scrollbar = ttk.Scrollbar(canvas_frame, orient=tk.VERTICAL, command=self.img_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.img_listbox.config(yscrollcommand=scrollbar.set)

        self.preview_label = ttk.Label(right_frame, text="图片预览")
        self.preview_label.pack(pady=10)

    # --- 逻辑功能 ---

    def log(self, message):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"[{time.strftime('%H:%M:%S')}] {message}\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def browse_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.excel_path.set(path)
            self.log(f"已加载 Excel: {os.path.basename(path)}")

    def refresh_image_list(self):
        self.img_listbox.delete(0, tk.END)
        for f in os.listdir(self.screenshot_dir):
            if f.lower().endswith(('.png', '.jpg', '.jpeg')):
                self.img_listbox.insert(tk.END, f)

    def on_image_select(self, event):
        selection = self.img_listbox.curselection()
        if selection:
            img_name = self.img_listbox.get(selection[0])
            self.selected_img_name.set(img_name)
            self.show_preview(img_name)

    def show_preview(self, img_name):
        path = os.path.join(self.screenshot_dir, img_name)
        img = Image.open(path)
        img.thumbnail((250, 200))
        photo = ImageTk.PhotoImage(img)
        self.preview_label.config(image=photo, text="")
        self.preview_label.image = photo

    def import_image(self):
        path = filedialog.askopenfilename(filetypes=[("Image files", "*.png *.jpg *.jpeg")])
        if path:
            ext = os.path.splitext(path)[1]
            new_name = f"imported_{int(time.time())}{ext}"
            new_path = os.path.join(self.screenshot_dir, new_name)
            Image.open(path).save(new_path)
            self.refresh_image_list()
            self.log(f"已导入图片: {new_name}")

    # --- 截图工具实现 ---
    def start_snipping(self):
        self.root.withdraw() # 隐藏主窗口
        time.sleep(0.3)

        snipper = SnippingTool()
        self.root.wait_window(snipper.top)

        if snipper.rect:
            x1, y1, x2, y2 = snipper.rect
            img = ImageGrab.grab(bbox=(x1, y1, x2, y2))
            name = f"snip_{int(time.time())}.png"
            img.save(os.path.join(self.screenshot_dir, name))
            self.refresh_image_list()
            self.log(f"截图已保存: {name}")

        self.root.deiconify() # 恢复主窗口

    # --- 核心任务执行 ---
    def start_task_thread(self):
        if self.is_running: return

        # 校验输入
        if not self.excel_path.get():
            messagebox.showerror("错误", "请先选择 Excel 文件")
            return
        if not self.selected_img_name.get():
            messagebox.showerror("错误", "请从截图库选择一个搜索目标图片")
            return

        self.is_running = True
        self.btn_run.config(state=tk.DISABLED, text="正在运行...")
        threading.Thread(target=self.run_automation, daemon=True).start()

    def run_automation(self):
        try:
            df = pd.read_excel(self.excel_path.get())
            
            # 检查列是否存在
            if self.customer_col.get() not in df.columns:
                messagebox.showerror("错误", f"Excel 中找不到客户列: {self.customer_col.get()}")
                return
            if self.content_col.get() not in df.columns:
                messagebox.showerror("错误", f"Excel 中找不到内容列: {self.content_col.get()}")
                return
                
            # 强制转换类型，避免 float64 写入错误
            df[self.customer_col.get()] = df[self.customer_col.get()].astype(str)
            df[self.content_col.get()] = df[self.content_col.get()].astype(str)
            
            if self.status_col.get() not in df.columns:
                df[self.status_col.get()] = ""
            else:
                df[self.status_col.get()] = df[self.status_col.get()].astype(str)

            img_path = os.path.join(self.screenshot_dir, self.selected_img_name.get())

            self.log("任务开始，请确保目标窗口已打开。")
            time.sleep(3) # 给用户切换窗口时间

            for index, row in df.iterrows():
                if not self.is_running: break
                
                status_val = str(row[self.status_col.get()]).strip()
                if status_val == "成功": continue

                customer = str(row[self.customer_col.get()]).strip()
                current_msg = str(row[self.content_col.get()]).strip()
                
                if not customer or customer == 'nan': continue
                if not current_msg or current_msg == 'nan':
                    self.log(f"⚠️ 跳过 {customer}: 消息内容为空")
                    continue

                try:
                    self.log(f"正在处理: {customer}")

                    # 1. 定位搜索框 (灰度匹配提速)
                    loc = pyautogui.locateCenterOnScreen(img_path, confidence=0.7, grayscale=True)
                    if loc:
                        pyautogui.click(loc)
                    else:
                        pyautogui.hotkey('ctrl', 'f')

                    time.sleep(0.3) # 缩短等待

                    # 2. 清空并输入
                    pyautogui.hotkey('ctrl', 'a')
                    pyautogui.press('backspace')

                    pyperclip.copy(customer)
                    pyautogui.hotkey('ctrl', 'v')
                    time.sleep(0.8) # 千牛搜索通常 0.8s 足够出结果

                    # 3. 选中结果并激活
                    pyautogui.press('enter')
                    time.sleep(0.6) # 窗口切换等待

                    # 4. 再次回车
                    pyautogui.press('enter')
                    time.sleep(0.2)

                    # 5. 发送内容
                    pyperclip.copy(current_msg)
                    pyautogui.hotkey('ctrl', 'v')
                    time.sleep(0.2)
                    pyautogui.press('enter')

                    df.at[index, self.status_col.get()] = "成功"
                    self.log(f"✅ {customer} 发送成功")

                except Exception as e:
                    self.log(f"❌ {customer} 失败: {str(e)}")
                    df.at[index, self.status_col.get()] = f"失败: {str(e)}"

                # 实时保存（处理权限被占用的情况）
                try:
                    df.to_excel(self.excel_path.get(), index=False)
                except PermissionError:
                    self.log("⚠️ 无法保存 Excel！请关闭正在运行的 Excel/WPS 软件后再试。")
                except Exception as save_err:
                    self.log(f"保存失败: {str(save_err)}")
                
                time.sleep(0.5) 

            self.log("--- 任务全部完成 ---")
            messagebox.showinfo("任务完成", "恭喜！所有客户的消息已发送完毕。")
        except Exception as e:
            self.log(f"系统错误: {str(e)}")
        finally:
            self.is_running = False
            self.btn_run.config(state=tk.NORMAL, text="开始自动发送")

# --- 辅助类：透明截图遮罩 ---
class SnippingTool:
    def __init__(self):
        self.top = tk.Toplevel()
        self.top.attributes("-alpha", 0.3) # 透明度
        self.top.attributes("-fullscreen", True)
        self.top.attributes("-topmost", True)
        self.top.config(cursor="cross")

        self.canvas = tk.Canvas(self.top, cursor="cross", bg="grey")
        self.canvas.pack(fill=tk.BOTH, expand=True)

        self.rect = None
        self.start_x = None
        self.start_y = None
        self.current_rect = None

        self.canvas.bind("<ButtonPress-1>", self.on_press)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        self.top.bind("<Escape>", lambda e: self.top.destroy())

    def on_press(self, event):
        self.start_x = event.x
        self.start_y = event.y
        self.current_rect = self.canvas.create_rectangle(self.start_x, self.start_y, 1, 1, outline='red', width=2)

    def on_drag(self, event):
        self.canvas.coords(self.current_rect, self.start_x, self.start_y, event.x, event.y)

    def on_release(self, event):
        end_x, end_y = event.x, event.y
        self.rect = (min(self.start_x, end_x), min(self.start_y, end_y),
                     max(self.start_x, end_x), max(self.start_y, end_y))
        self.top.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = AutoSenderApp(root)
    root.mainloop()
