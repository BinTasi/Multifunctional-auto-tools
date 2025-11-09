@echo off

REM 设置命令提示符的标题
TITLE 多功能自动化工具 V1.0

REM 切换到脚本所在目录
cd /d %~dp0

REM 检查Python是否安装
python --version >nul 2>nul
if %errorlevel% neq 0 (
    echo 错误：未找到Python环境！
    echo 请先安装Python 3.6或更高版本。
    echo 下载地址：https://www.python.org/
    pause
    exit /b 1
)

REM 检查并安装依赖包
echo 正在检查依赖包...
if exist requirements.txt (
    echo 正在安装所需依赖包...
    pip install -r requirements.txt --user
    if %errorlevel% neq 0 (
        echo 警告：部分依赖包安装失败，可能会影响功能正常使用
        echo 请尝试以管理员身份运行此脚本，或手动安装依赖包
    )
) else (
    echo 未找到requirements.txt文件，尝试直接安装必要的包...
    pip install pyautogui keyboard openpyxl pandas --user
)

REM 创建日志目录
mkdir logs >nul 2>nul

echo 依赖包检查完成

REM 启动主程序
echo 正在启动多功能自动化工具...
echo 程序运行中...
python main.py

REM 程序退出后暂停显示
echo 程序已退出
pause