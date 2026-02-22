# 自动化营销助手 (Automated Marketing Assistant)

这是一个基于 Python 的自动化营销工具，旨在通过模拟鼠标和键盘操作，根据 Excel 表格中的数据自动向指定客户发送消息。它特别适用于需要大量重复性搜索和消息发送的场景（如千牛、抖音商家版、京麦等客户端）。

## 项目概览 (Project Overview)

- **核心功能**: 
  - 自动读取 Excel 表格中的客户信息和消息内容。
  - 使用图像识别定位搜索框或特定按钮。
  - 自动完成“搜索 -> 选中 -> 输入内容 -> 发送”的全流程。
  - 实时回写发送状态到 Excel 表格。
  - 内置简单的截图工具，用于获取目标窗口的特征图。
- **主要技术栈**:
  - **Python**: 核心开发语言。
  - **Tkinter**: 构建图形用户界面 (GUI)。
  - **PyAutoGUI**: 实现屏幕定位、鼠标点击和按键模拟。
  - **Pandas & Openpyxl**: 处理 Excel 数据的读取与保存。
  - **Pyperclip**: 用于处理剪贴板数据，支持中文输入。
  - **OpenCV (opencv-python)**: 辅助 PyAutoGUI 进行图像匹配（提高识别精度）。
  - **Pillow (PIL)**: 用于截图库的预览和图像处理。

## 项目结构 (Project Structure)

- `auto_app.py`: **主 GUI 应用程序**。提供可视化的配置界面、截图库管理及任务执行日志。
- `auto_sender.py`: **脚本版执行器**。通过配置文件直接运行的自动化逻辑，适合进阶用户。
- `init_data.py`: **初始化脚本**。用于生成包含测试数据的 `test_data.xlsx` 文件。
- `test_page.html`: **测试页面**。一个模拟搜索环境的 HTML 文件，可用于在本地浏览器中测试自动化逻辑。
- `requirements.txt`: 项目依赖列表。
- `screenshots/`: (运行后生成) 存放用于定位的特征截图。

## 运行与构建 (Building and Running)

### 1. 环境准备
确保已安装 Python 3.x。

```bash
# 安装依赖
pip install -r requirements.txt
```

### 2. 初始化数据
生成测试用的 Excel 文件：
```bash
python init_data.py
```

### 3. 运行程序
**方式 A: 运行 GUI 界面 (推荐)**
```bash
python auto_app.py
```
1. 选择 Excel 文件。
2. 配置检索列（客户名称）和状态回写列。
3. 使用“立即截图”功能截取目标客户端的搜索框。
4. 在截图库中选中该截图。
5. 点击“开始自动发送”。

**方式 B: 运行脚本版本**
```bash
# 先修改 auto_sender.py 中的 CONFIG 配置
python auto_sender.py
```

## 开发规约与提示 (Development Conventions)

- **安全停止**: 程序开启了 PyAutoGUI 的 `FAILSAFE` 功能。**如果发生意外，请迅速将鼠标移动到屏幕的左上角**，程序会立即终止运行。
- **图像识别**: 定位依赖于 `screenshots/` 目录下的图片。截图时请尽量保持原始比例且背景清晰，以提高匹配成功率 (`confidence` 默认设为 0.7-0.8)。
- **延时策略**: 自动化操作中加入了适当的 `time.sleep`，以适应不同客户端的响应速度。如果网络延迟较大，可在 `auto_app.py` 或 `auto_sender.py` 中调整等待时间。
- **中文支持**: 推荐使用 `pyperclip.copy()` + `ctrl+v` 的组合方式发送中文，以避免 PyAutoGUI 直接 `typewrite` 可能出现的字符乱码问题。

## 待办事项 (TODO)
- [ ] 支持更多配置化的延时参数。
- [ ] 增加多截图轮询定位功能，提高容错性。
- [ ] 支持发送本地图片或文件。
