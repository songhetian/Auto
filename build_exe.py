import os
import subprocess
import sys

def build():
    # 1. 安装/更新打包工具
    print("Step 1: Preparing PyInstaller...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller"])

    # 2. 修正后的瘦身列表
    print("Step 2: Installing dependencies...")
    dependencies = ["pandas", "pyautogui", "pyperclip", "pygetwindow", "pillow", "openpyxl", "opencv-python", "pyinstaller"]
    subprocess.check_call([sys.executable, "-m", "pip", "install"] + dependencies)

    # 只排除那些确实非常巨大且不干扰运行的库
    excludes = ["matplotlib", "scipy", "notebook", "jedi", "IPython", "test", "unittest"]
    
    exclude_args = []
    for mod in excludes:
        exclude_args.extend(["--exclude-module", mod])

    # 3. 执行单文件打包命令
    exe_name = "自动化营销助手_RPA"
    cmd = [
        "pyinstaller",
        "--noconsole",
        "--onefile",    # 确保生成单文件
        "--clean",
        "--name", exe_name,
    ] + exclude_args + ["auto_app.py"]

    print(f"Step 2: Re-building ONE-FILE EXE... Fixing 'unittest' error.")
    
    try:
        subprocess.check_call(cmd)
        print("\n" + "="*40)
        print("✅ 打包修复成功！")
        print(f"单文件 EXE 位置: {os.path.join(os.getcwd(), 'dist', exe_name + '.exe')}")
        print("="*40)
    except subprocess.CalledProcessError as e:
        print(f"❌ 打包失败: {e}")

if __name__ == "__main__":
    build()
