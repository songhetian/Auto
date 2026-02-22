import pandas as pd
import pyautogui
import pyperclip
import time
import os
import sys

# ================= 配置区 =================
CONFIG = {
    "EXCEL_PATH": "test_data.xlsx",
    "COL_CUSTOMER": "客户名称",      # Excel中客户名的列名
    "COL_CONTENT": "发送消息内容",    # Excel中发送内容的列名
    "COL_STATUS": "发送状态",        # 标记发送结果的列名
    "SCREENSHOT_DIR": "screenshots", # 截图库存放目录
    "SEARCH_IMG": "search_box.png",  # 搜索框的特征截图文件名
    "CONFIDENCE": 0.8,               # 图像识别匹配度 (0-1)
    "WAIT_TIME": 1.5                 # 步骤间的等待秒数
}

# ================= 核心逻辑 =================

def init_env():
    """初始化截图库环境"""
    if not os.path.exists(CONFIG["SCREENSHOT_DIR"]):
        os.makedirs(CONFIG["SCREENSHOT_DIR"])
        print(f"已创建截图目录: {CONFIG['SCREENSHOT_DIR']}")

    search_path = os.path.join(CONFIG["SCREENSHOT_DIR"], CONFIG["SEARCH_IMG"])
    if not os.path.exists(search_path):
        print(f"提示: 请将搜索框的截图保存为 '{search_path}' 后再运行。")
        # 如果是真实运行，这里可以加一个简单的截图辅助引导，目前先提醒
        return False
    return True

def process_send():
    if not init_env():
        return

    # 1. 加载 Excel
    try:
        df = pd.read_excel(CONFIG["EXCEL_PATH"])
    except Exception as e:
        print(f"错误: 无法读取 Excel 文件: {e}")
        return

    # 确保状态列存在
    if CONFIG["COL_STATUS"] not in df.columns:
        df[CONFIG["COL_STATUS"]] = ""

    print("--- 自动化任务开始 ---")

    # 2. 遍历每一行
    for index, row in df.iterrows():
        customer = str(row[CONFIG["COL_CUSTOMER"]])
        content = str(row[CONFIG["COL_CONTENT"]])
        status = str(row[CONFIG["COL_STATUS"]])

        # 跳过已成功发送的行
        if status == "成功":
            print(f"跳过已发送客户: {customer}")
            continue

        try:
            print(f"正在定位并发送至: {customer}...")

            # --- A. 定位搜索框 ---
            search_img_path = os.path.join(CONFIG["SCREENSHOT_DIR"], CONFIG["SEARCH_IMG"])
            location = pyautogui.locateCenterOnScreen(search_img_path, confidence=CONFIG["CONFIDENCE"])

            if location is None:
                raise Exception("未能在屏幕上识别到搜索框，请确保窗口未被遮挡。")

            # 点击搜索框
            pyautogui.click(location)
            time.sleep(0.5)

            # 清空旧内容并输入客户名
            pyautogui.hotkey('ctrl', 'a')
            pyautogui.press('backspace')

            pyperclip.copy(customer)
            pyautogui.hotkey('ctrl', 'v')
            time.sleep(CONFIG["WAIT_TIME"]) # 等待搜索结果出现

            # --- B. 进入聊天框 ---
            # 逻辑：第一次回车选中第一个结果，第二次回车聚焦到输入框
            pyautogui.press('enter')
            time.sleep(1)
            pyautogui.press('enter')
            time.sleep(0.5)

            # --- C. 发送消息 ---
            pyperclip.copy(content)
            pyautogui.hotkey('ctrl', 'v')
            time.sleep(0.5)
            pyautogui.press('enter')

            # --- D. 更新状态 ---
            df.at[index, CONFIG["COL_STATUS"]] = "成功"
            print(f"发送成功: {customer}")

        except Exception as e:
            error_msg = f"失败: {str(e)}"
            df.at[index, CONFIG["COL_STATUS"]] = error_msg
            print(f"处理 {customer} 时发生异常: {e}")
            # 继续执行下一行，不中断

        finally:
            # 每执行完一个客户即保存一次 Excel，确保数据安全
            df.to_excel(CONFIG["EXCEL_PATH"], index=False)
            # 给系统留一点响应时间
            time.sleep(2)

    print("--- 所有任务处理完毕 ---")

if __name__ == "__main__":
    # 提醒用户切换到测试页面或目标客户端
    print("请在 5 秒内切换到你的目标窗口（如浏览器测试页或千牛）...")
    time.sleep(5)
    process_send()
